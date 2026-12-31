//! Pin lifetime and policy: own-window vs preview-window state, hover teardown, deferred
//! preview hide, `PinCommand` queue, front/band flags, and the pin's `CONFIG` gate readers.

use super::pin_trace::{self, note_pin_trace};
use super::*;

/// `Fact<AtomicBool>` in `src/app/seam.rs`: a standing pin was asked to come down.
/// Writers (`src/ui/preview_window/requests.rs::request_pin_end` ->
/// `src/app/seam.rs::ask_the_pin_to_come_down`): Explorer hook when `!pin_may_stand` (previews
/// off / trigger key / pin gate closed), pin hand-over roads (`pin_input.rs` OpenWith,
/// `pin_menu.rs::pin_menu_hand_off_release`, `pin_walk.rs::open_the_pinned_file`),
/// custom-preview open in `event_loop.rs`, and `window_proc.rs::close_asked_of_the_window`
/// (Shell close/Alt+F4, `WM_POWERBROADCAST` resume). The loop swaps it on its tick ->
/// `end_pin_state(Reason::Asked)` (same `end_pin` road as the caption close). GOTCHA: a
/// detached window swaps and ignores it. Re-exported here for `preview_window` callers.
pub(super) use crate::app::seam::PIN_END_REQUESTED;

/// `Fact<AtomicBool>` in `src/app/seam.rs`: put the pin's card/bubble menu away without ending
/// the pin. Raised by the Explorer hook
/// (`src/shell/explorer_hook/window_state.rs::pin_menu_dismiss_ask`) through
/// `src/ui/preview_window/requests.rs::request_pin_menu_dismiss`
/// when a press lands outside the pin's own windows; the pin window is `WS_EX_NOACTIVATE` and
/// holds no capture, so the hook poll is the only side that sees a press on another window.
/// `src/ui/preview_window/pin_menu.rs::take_pin_menu_dismiss` swaps it on the loop tick and
/// closes the card and/or bubble menu; the pin stays standing. GOTCHA: a press on the card
/// menu, bubble menu or bubble itself counts as the pin's own and does not raise the ask.
pub(super) use crate::app::seam::PIN_MENU_DISMISS_REQUESTED;

/// `UNIT`: ms; one frame (`FRAME_WAIT_MS`, 16 ms). Non-blocking delay before hiding
/// `PREVIEW_HWND` after an own-window pin's show, so DWM commits `REAL_PIN_HWND` (created with
/// `WS_CLIPCHILDREN`) before the hover's layered surface disappears.
pub(super) const DEFERRED_PREVIEW_HIDE_DELAY: Duration = Duration::from_millis(FRAME_WAIT_MS);

/// Pending hover-preview hide scheduled by `show_pinned_window` on handoff to an own-window pin.
/// `hwnd` is `PREVIEW_HWND` as isize; `deadline` is the earliest tick that may hide it.
#[derive(Clone, Copy)]
struct DeferredPreviewHide {
    hwnd: isize,
    deadline: Instant,
}

// INVARIANT: at most one pending hide (single `PREVIEW_HWND`); a later schedule overwrites it.
static DEFERRED_PREVIEW_HIDE: Mutex<Option<DeferredPreviewHide>> = Mutex::new(None);

/// True while the 1-frame handoff hide of the hover preview is still scheduled.
/// CONTRACT: `src/ui/preview_window/hover_facts.rs` treats the preview as not under the pointer
/// while this is true, so the wheel does not stay claimed by a leaving hover.
pub(super) fn is_deferred_preview_hide_pending() -> bool {
    DEFERRED_PREVIEW_HIDE
        .lock()
        .ok()
        .is_some_and(|slot| slot.is_some())
}

/// Clear any pending handoff hide without hiding the window or dropping its layered surface.
pub(super) fn cancel_deferred_preview_hide() {
    if let Ok(mut slot) = DEFERRED_PREVIEW_HIDE.lock() {
        *slot = None;
    }
}

/// Loop-exit flush: hide any pending preview now, ignoring its deadline, and drop its layered
/// surface (`forget_layered_surface`).
pub(super) fn flush_deferred_preview_hide() {
    let pending = DEFERRED_PREVIEW_HIDE
        .lock()
        .ok()
        .and_then(|mut slot| slot.take());
    if let Some(pending) = pending {
        if pending.hwnd != 0 {
            // SAFETY: raw `ShowWindow(SW_HIDE)` on the stored preview HWND (`0` guarded); a dead
            // handle is a harmless FFI error, no deref.
            let _ = unsafe { ShowWindow(HWND(pending.hwnd as *mut _), SW_HIDE) };
            // Drop the hidden preview's cached layered surface: nothing paints it while the pin
            // stands and the 5 s idle release (`IDLE_SURFACES_AFTER`) never runs while pinned.
            forget_layered_surface(pending.hwnd);
        }
    }
}

/// Hide the pending preview once `now >= deadline` (`show_pinned_window` handoff); returns
/// whether a hide fired. Drops the preview's layered surface like `flush_deferred_preview_hide`.
pub(super) fn poll_deferred_preview_hide(now: Instant) -> bool {
    let due = DEFERRED_PREVIEW_HIDE
        .lock()
        .ok()
        .and_then(|mut slot| match *slot {
            Some(pending) if now >= pending.deadline => slot.take(),
            _ => None,
        });
    if let Some(pending) = due {
        if pending.hwnd != 0 {
            // SAFETY: raw `ShowWindow(SW_HIDE)` on the stored preview HWND (`0` guarded); a dead
            // handle is a harmless FFI error, no deref.
            let _ = unsafe { ShowWindow(HWND(pending.hwnd as *mut _), SW_HIDE) };
            // Scheduled only on handoff to an own-window pin (see `show_pinned_window`); the
            // hover preview's cached layered surface is no longer owed (`forget_layered_surface`).
            forget_layered_surface(pending.hwnd);
        }
        return true;
    }
    false
}

/// Remaining time until the pending preview hide is due, clamped to `1..=FRAME_WAIT_MS` ms so it
/// can cap the loop wait without sleeping 0; `None` when no hide is pending (or lock poisoned).
pub(super) fn deferred_preview_hide_remaining_ms(now: Instant) -> Option<u64> {
    let slot = DEFERRED_PREVIEW_HIDE.lock().ok()?;
    let pending = (*slot)?;
    let rem = pending.deadline.saturating_duration_since(now).as_millis();
    Some(rem.clamp(1, FRAME_WAIT_MS as u128) as u64)
}

/// Place `preview` directly behind `below` (insert-after; drops topmost if `below` is
/// non-topmost), then schedule its `SW_HIDE` at `now + DEFERRED_PREVIEW_HIDE_DELAY`.
/// CONTRACT: placement is one `SetWindowPos(SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE)`, skipped
/// when `below` is invalid or equals `preview`; `now` lets tests drive the deadline.
/// SAFETY: raw HWNDs, no deref; `preview` is this app's preview window and `below` the pin window
/// or a visible film host. Dead handles later in `poll`/`flush` make `ShowWindow` fail harmlessly.
pub(super) unsafe fn schedule_deferred_preview_hide_at(preview: HWND, below: HWND, now: Instant) {
    if !below.is_invalid() && below != preview {
        let _ = SetWindowPos(
            preview,
            below,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    if let Ok(mut slot) = DEFERRED_PREVIEW_HIDE.lock() {
        *slot = Some(DeferredPreviewHide {
            hwnd: preview.0 as isize,
            deadline: now + DEFERRED_PREVIEW_HIDE_DELAY,
        });
    }
}

/// `schedule_deferred_preview_hide_at` with `Instant::now()`; SAFETY as there.
pub(super) unsafe fn schedule_deferred_preview_hide(preview: HWND, below: HWND) {
    schedule_deferred_preview_hide_at(preview, below, Instant::now());
}

/// `pinned() && pin_is_its_own_window()`: a hover's `Hide` (or the resume-from-sleep reset) must
/// not tear down an own-window pin's window/media/host; only the pin's own end takes it down.
/// WHY: a `Hide` posted before take-up can still be in the channel when the pin is up.
/// Also true while collapsed into its bubble: the pin's window is still the pin's.
/// Callers: `take_the_hover_down`, resume reset in `src/ui/preview_window/event_loop.rs`.
pub(super) fn a_pin_owns_the_window_a_hide_would_take_down() -> bool {
    pinned() && pin_is_its_own_window()
}

/// Teardown a hover's `Hide` (and the resume-from-sleep reset) performs.
/// CONTRACT: the hover's window always hides; pin holdings are spared only when
/// `a_pin_owns_the_window_a_hide_would_take_down()`.
/// - Own-window pin: skips `hide_real_pin_window`, `webview_preview::hide` for an engine pin
///   (`MediaType::is_engine`: `EngineSvg | EngineFont`), `CURRENT_MEDIA` teardown,
///   `current_video_path`/`video_pos` clear and hover film-host teardown; drops `hwnd`'s
///   layered surface.
/// - Otherwise (preview-window pin or no pin): full hover teardown — info panel, real pin
///   window, webview, media stop + clear, film path/box clear, hover host hidden (warm model
///   stands) or destroyed.
///
/// XREF tests (`src/ui/preview_window/tests/pin_film_host_window.rs`):
/// `a_late_hide_leaves_the_pins_window_host_and_media_alone`,
/// `a_hide_with_the_pin_in_the_preview_window_takes_the_hover_down`.
/// SAFETY: `hwnd` is this app's preview/hover window (or a test window); the `&mut` refs are the
/// loop's own; Win32 calls act only on this app's windows and state.
pub(super) unsafe fn take_the_hover_down(
    hwnd: HWND,
    current_video_path: &mut Option<PathBuf>,
    video_pos: &mut ScreenRegion,
) {
    let pin_owns_the_window = a_pin_owns_the_window_a_hide_would_take_down();
    note_pin_trace!(
        "hide pinned {} own {} skip_pin_teardown {} path {}",
        pinned() as u8,
        pin_is_its_own_window() as u8,
        pin_owns_the_window as u8,
        current_video_path.is_some() as u8,
    );

    // Hover chrome and any pending deferred hide go with the hover; the engine page's own window
    // is separate from `hwnd` and is hidden below (`webview_preview::hide`).
    cancel_deferred_preview_hide();
    hover_chrome::dismiss_hover();
    // WHY skipped for an own-window pin: the persistent `Info Panel` belongs to the standing pin
    // (`pin_info_panel::sync` owns it via `pinned_window()`); hiding it on a late hover `Hide`
    // would force a repaint next tick (see `a_late_hide_leaves_the_pins_window_host_and_media_alone`).
    if !pin_owns_the_window {
        pin_info_panel::hide();
    }
    // SAFETY: raw `ShowWindow(SW_HIDE)` on `hwnd` (the hover's preview window or a test window).
    let _ = unsafe { ShowWindow(hwnd, SW_HIDE) };
    if pin_owns_the_window {
        // Drop the hidden preview's layered surface now: the 5 s idle release (`IDLE_SURFACES_AFTER`)
        // never runs while a pin stands (`nothing_is_on_screen` requires `!pinned()`).
        forget_layered_surface(hwnd.0 as isize);
    } else {
        // Also hides the pin info panel and `REAL_PIN_HWND` (`pin_real_window::hide_real_pin_window`).
        // SAFETY: acts only on this app's own pin window slot; raw `ShowWindow(SW_HIDE)`.
        unsafe { pin_real_window::hide_real_pin_window() };
    }
    clear_pointer_hold();
    // GOTCHA: never hide the shared WebView2 page for an own-window engine pin (`is_engine()` =
    // `EngineSvg | EngineFont`): that page's window is the pin's band. Take-up puts the engine
    // kind in `CURRENT_MEDIA` and stores the own-window flag before `install`/`show_pinned_window`
    // (`pin_install.rs::{take_up_pinned_window_with_facts, take_up_a_cold_pin}`); hiding it would
    // leave an own-window pin on an empty band.
    if !(pin_owns_the_window && current_media_type().is_some_and(|kind| kind.is_engine())) {
        webview_preview::hide();
    }

    if pin_owns_the_window {
        return;
    }

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(ref mut media) = *current {
            media.cancel_background_work();
            stop_video_playback(media);
        }
        *current = None;
    }
    // INVARIANT: clear the loop's hover-film record even when a model stays warm; a stale
    // `current_video_path` would make away flush and idle surface release believe a player is on
    // screen (`event_loop.rs`: `nothing_is_on_screen` requires `current_video_path.is_none()`).
    // The warm file is remembered in `hover_film_host::WARM_MODEL` (`the_warm_model_holds`), not
    // here; `kill_stray_video_process` skips the warm pid (`the_warm_model_is`).
    *current_video_path = None;
    *video_pos = (0, 0, 0, 0);

    // GOTCHA: a warm model's host *is* the kept picture; `take_down_the_hover_film_host` below
    // would destroy the host and kill the viewer. Hide it instead so its TTL starts
    // (`hide_the_hover_film_host` stamps `idle_since`). Covers a hover that just parked its model
    // in `stop_video_playback` -> `keep_a_model_warm` above, and a hover begun at a warm model
    // (`the_warm_model_is_back` re-showed the host; no process was kept this time).
    if hover_film_host::a_model_is_kept_warm() {
        // Idempotent when `keep_a_model_warm` already hid the host; needed when a hover begun at a
        // warm model showed it again.
        hover_film_host::hide_the_hover_film_host();
        return;
    }

    // SAFETY: destroys/kills only this app's own hover film host and warm model; off the host's
    // creating thread it posts `ShowWindowAsync`/forgets a dead handle instead of destroying.
    unsafe { hover_film_host::take_down_the_hover_film_host() };
}

impl PinnedPreview {
    /// Window box in screen px: `self.content` with `caption` rows added above and
    /// `pinned_transport_height(dpi, transport_bar)` below (`pinned_window_box_of`), or `content`
    /// unchanged when `self.overlay` (chrome drawn over the media); plus `playlist_rows(self)`
    /// rows below for a sound card's playlist band.
    /// CONTRACT: the band is window rows, not media: controls, paint and presses map against
    /// `content` / the media band (`pinned_media_band_rows`), never this box
    /// (`pin_playlist::{pin_playlist_band, playlist_rows}`).
    pub(super) fn window_box(&self) -> ScreenRegion {
        let (left, top, right, bottom) = pinned_window_box_of(
            self.content,
            self.dpi,
            self.transport_bar,
            self.overlay,
            self.caption,
        );

        (left, top, right, bottom + pin_playlist::playlist_rows(self))
    }

    /// `((right - left).max(1), (bottom - top).max(1))` from `window_box()` — the full window
    /// including the sound card's playlist band; UNIT: physical px.
    pub(super) fn window_size(&self) -> (i32, i32) {
        let window = self.window_box();
        ((window.2 - window.0).max(1), (window.3 - window.1).max(1))
    }

    /// Edge/corner of this pin's remembered `window_size()` at `self.dpi` for window-local
    /// `(x, y)`; pure delegate to `pin_resize_edge` (called by
    /// `src/ui/preview_window/pin_input.rs::pinned_press_on` only when the live client rect
    /// cannot be read).
    pub(super) fn resize_edge(&self, x: i32, y: i32) -> Option<PinResize> {
        pin_resize_edge(self.window_size(), self.dpi, x, y)
    }
}

/// Edge/corner of a `size`-px window at `dpi` that window-local `(x, y)` hits; `None` interior
/// or outside. UNIT: physical px; `x` in `0..width`, `y` in `0..height`.
/// CONTRACT:
/// - `None` when `x < 0 || y < 0 || x >= width || y >= height`, when interior, or when
///   `width <= corner + border || height <= corner + border` (too small to separate bands).
/// - `border = max(logical_px(dpi, PIN_RESIZE_BORDER_PIXELS), 2)` (8.0 logical);
///   `corner = border + max(logical_px(dpi, PIN_RESIZE_CORNER_EXTRA_PIXELS), 1)` (4.0 logical).
/// - Side flags: `x < border`, `x >= width - border`, `y < border`, `y >= height - border`.
/// - Corner squares of side `corner` (e.g. `x < corner && y < corner`) set both adjacent flags,
///   even outside the side bands; the top-right one overlaps the caption's buttons.
///
/// Callers: `PinnedPreview::resize_edge`, `pin_input.rs::pinned_press_on`,
/// `pin_drag.rs::{pinned_set_cursor, pinned_engine_press_action}`; tests:
/// `src/ui/preview_window/tests/pin_edges.rs`.
pub(super) fn pin_resize_edge(size: (i32, i32), dpi: u32, x: i32, y: i32) -> Option<PinResize> {
    let (width, height) = size;
    // Only points inside the box can hit a band; otherwise a press aimed at another window or a
    // menu panel this window does not contain would begin a resize (see `pinned_press_on`).
    if x < 0 || y < 0 || x >= width || y >= height {
        return None;
    }
    let border = logical_px(dpi, PIN_RESIZE_BORDER_PIXELS).max(2);
    let corner = border + logical_px(dpi, PIN_RESIZE_CORNER_EXTRA_PIXELS).max(1);

    // Too small to separate side bands (they would overlap): no resize zones.
    if width <= corner + border || height <= corner + border {
        return None;
    }

    let mut edge = PinResize {
        left: x < border,
        top: y < border,
        right: x >= width - border,
        bottom: y >= height - border,
    };

    // Corner square (side `corner`, wider than `border`): both adjacent sides are set even when
    // the point is outside the side bands.
    if y < corner {
        if x < corner {
            edge.left = true;
            edge.top = true;
        } else if x >= width - corner {
            edge.right = true;
            edge.top = true;
        }
    } else if y >= height - corner {
        if x < corner {
            edge.left = true;
            edge.bottom = true;
        } else if x >= width - corner {
            edge.right = true;
            edge.bottom = true;
        }
    }

    (edge.left || edge.top || edge.right || edge.bottom).then_some(edge)
}

/// A drag of a pinned window: press-start pointer `from` (screen px), press-start window box
/// `window` (`ScreenRegion`, screen px), what the drag does, and how it ends.
#[derive(Clone, Copy)]
pub(super) struct PinDrag {
    pub(super) from: (i32, i32),
    pub(super) window: ScreenRegion,
    pub(super) action: PinDragAction,
    /// True when the press that began this drag was delivered to this window: its release
    /// arrives as a message and `pin_input.rs::pinned_release` ends it. False when the press was
    /// read from the Explorer hook's press on the engine's window
    /// (`pin_drag.rs::settle_pinned_engine_press`) or flipped by `pin_drag.rs::pin_capture_lost`
    /// when capture is taken while the button is still down: no guaranteed `WM_LBUTTONUP` here,
    /// so the tick follows/ends it from the button level (`settle_pinned_engine_drag` ->
    /// `apply_pin_drag` / `finish_pin_drag`).
    pub(super) delivered: bool,
    /// Last applied pointer position, screen px (`apply_pin_drag` early-returns while the live
    /// cursor equals it); seeded `(i32::MIN, i32::MIN)` by `begin_pin_drag`.
    pub(super) carried: (i32, i32),
}

#[derive(Clone, Copy)]
pub(super) enum PinDragAction {
    Move,
    Resize(PinResize),
    /// Picture pans inside the window instead of moving the window: begun by
    /// `pin_input.rs::begin_pin_pan` when the wheel has zoomed the picture inside its window
    /// (`PinZoom::picture_box(size)` differs from the whole client box). `from` is `zoom.pan` at
    /// press start (UNIT: device px, picture-centre offset from window centre); `apply_pin_drag`
    /// adds the pointer travel to `from`, scaled, so a drag is measured from press start.
    Pan {
        from: (f32, f32),
    },
}

/// Edges of the pin window held by a resize drag: a side sets one flag, a corner two
/// (`pin_resize_edge`). Callers ask `horizontal`/`vertical` for the cursor
/// (`pin_drag.rs::pinned_set_cursor`), the drag aspect rule (`pin_geometry.rs`) and the info
/// panel side (`pin_info_panel.rs`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct PinResize {
    pub(super) left: bool,
    pub(super) top: bool,
    pub(super) right: bool,
    pub(super) bottom: bool,
}

impl PinResize {
    /// Whether the drag moves the window's width, which a left or a right edge does.
    pub(super) fn horizontal(self) -> bool {
        self.left || self.right
    }

    /// Whether the drag moves its height, which a top or a bottom edge does.
    pub(super) fn vertical(self) -> bool {
        self.top || self.bottom
    }
}

/// Side of a display: which adjacent display a pin window is carried to
/// (`PinCommand::MoveToDisplay` -> `pin_geometry.rs::carry_pinned_window_to_the_display_beside`,
/// `displays.rs::the_display_beside`); two values because the Shell chords are
/// `Win`+`Shift`+`Left`/`Right` (`src/shell/key_input.rs::pin_win_chord`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum PinSide {
    Left,
    Right,
}

/// A command left for the preview loop: chrome clicks (caption buttons, card controls, menu
/// rows, bubble/taskbar stand-ins), keys
/// (`src/ui/preview_window/window_proc.rs::{pinned_key_command, hook_pin_key_command}`), or the
/// Shell (`the_pin_came_back`). The window procedure cannot act (media, player and browser are
/// the loop's), so commands queue in
/// `PinUp::commands` via `pin_window::ask_pin` and are drained by
/// `src/ui/preview_window/pin_geometry.rs::pin_command_request` (all leading caret moves in one
/// pass, then one non-caret command per tick; the rest re-queued in order by
/// `return_pin_commands`).
/// `pub(crate)`: re-exported from `src/ui/preview_window.rs`; all call sites are in
/// `src/ui/preview_window`. One door, whichever side of the app the gesture came from.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum PinCommand {
    /// Step the walk one file back in the order `src/ui/preview_window/pin_navigation.rs`
    /// resolves for the loop (loop owns `CONFIG`/nav order). What a `Left` arrow asks for
    /// (`window_proc.rs::pinned_key_command`): the focused text page's caret takes it first
    /// (`text_caret::command_move`), else `step_pinned_file(-1)`. A chrome chevron over a pin of
    /// any kind wants the walk only: `PreviousFile`.
    Previous,
    /// Step the walk one file on. `Right` arrow: focused text page caret moves a char/word
    /// (`text_caret::command_move`), else `step_pinned_file(1)`.
    Next,
    /// Walk one file back unconditionally: asked by caption chevrons, the sound card's Previous
    /// control, the menu's `Previous File` row, the collapse bubble's own and the taskbar
    /// thumbnail's button. WHY separate from `Previous`: a chrome press is the folder's even
    /// over a focused text page (as `Previous` it would move the caret instead;
    /// `pin_command_request`).
    PreviousFile,
    /// Walk one file on unconditionally (same askers as `PreviousFile`).
    NextFile,
    /// Collapse into `pin_minimize_to()`'s target (`pin_bubble.rs::collapse_pin`); askers:
    /// caption/sound-card Minimize and `Win`+Down (`window_proc.rs::hook_pin_win_chord`).
    Minimize,
    /// Collapse into `target` anchored on the minimize button's box (`collapse_pin_to(target)`)
    /// instead of `pin_minimize_to()`'s setting. Askers: right-click menu `To Taskbar` on a card
    /// (`MinimizeTo(Taskbar)`, `src/ui/preview_window/pin_menu.rs::card_menu_press`) and on a
    /// non-card pinned window (`src/ui/preview_window/pin_menu.rs::shared_menu_press`);
    /// `To Bubble` on a standing pin uses `MinimizeToAt`. (The bubble menu passes
    /// `MinimizeTo(Bubble)` through `shared_menu_row_press`, unused there: `To Bubble` is
    /// standing-only.)
    MinimizeTo(PinMinimizeTo),
    /// Collapse into `target` with the bubble centred on screen point `(x, y)` instead of the
    /// minimize button's box (`collapse_pin_to_at(target, Some(point))`); asked by the
    /// right-click menu's `To Bubble` row (`MinimizeToAt(Bubble, (x, y))`, the press point).
    MinimizeToAt(PinMinimizeTo, (i32, i32)),
    /// Toggle maximize/restore (`pin_geometry.rs::toggle_pin_maximized`): caption/card Maximize
    /// button, bubble menu Maximize row, and right-click middle zone
    /// (`pin_menu.rs::pin_right_click_zone`).
    Maximize,
    /// Carry the pin window to the adjacent display (`Win`+`Shift`+`Left`/`Right` while the pin
    /// holds the keyboard: `src/shell/key_input.rs::pin_win_chord` ->
    /// `window_proc.rs::hook_pin_win_chord` ->
    /// `pin_geometry.rs::carry_pinned_window_to_the_display_beside`). CONTRACT: an unmaximized
    /// pin moves at the same pixel size via `carried_pin_box` (offset from source work-area
    /// centre, slid along edges; refused when no display is on that side or the target work
    /// area is smaller — never scaled). A maximized pin stays maximized: refit to the target display
    /// (`pin_maximize_decided` at target DPI/screen height), translate `restore`, update
    /// dpi/screen_height/caption/content/bound, reset zoom, request `PreviewMessage::PinBox`.
    /// WHY a command, not a Shell move: the remembered pin box (`pin.content`/`window_box()`) is
    /// what `show_pinned_window`/relayout place the window from, and siblings must follow
    /// (`place_pinned_siblings`); a Shell move would leave state and window out of step.
    MoveToDisplay(PinSide),
    /// Reset the window to the size the scaling settings give the pin's kind, centred on its
    /// display (`pin_geometry.rs::reset_pinned_size`): second press of a double-click when
    /// `pin_double_click_center` and `pin_double_click_reset_size` are both on
    /// (`pin_input.rs::press_carries_the_pin`; otherwise the pair only centres). Writes
    /// `pin.content`/`pin.restore = None` and requests `PreviewMessage::PinBox`.
    ResetSize,
    /// End the pin (`end_pin_state(Reason::Closed)`): caption/card Close, `Esc`, menu Close,
    /// taskbar close.
    Close,
    /// Bring a collapsed pin back (`restore_pin(.., PinRestore::Pressed)`): unmoved click on the
    /// bubble (`pin_bubble.rs::bubble_click_restores`) or taskbar stand-in click while collapsed
    /// (`pin_taskbar.rs::handle_taskbar_restore`).
    Restore,
    /// Shell restored a taskbar-collapsed own-window pin: `the_pin_came_back` (WM_SIZE
    /// SIZE_RESTORED) asks it; `restore_pin(.., PinRestore::TheShell)` follows state + parked
    /// playback without taking focus (see `the_pin_came_back` for why not WM_SYSCOMMAND/!IsIconic).
    CameBack,
    /// Second press of the pin key targeting a standing pin: `Space` where the pin key includes
    /// Space (default `pin_key` = `mouse3,space`); the mouse-button half is counted as a pin
    /// press and answered in `event_loop.rs` (`pin_key_closes_the_pin`/`pin_key_restores_bubble`).
    /// CONTRACT (`pin_geometry.rs::pin_command_request`): collapsed -> `restore_pin(Pressed)`;
    /// else if `pin_shortcuts_prioritize()` or `!a_space_shortcut_is_in_charge_of(kind)`
    /// (`Video`/`NativeVideo`/`Audio` only) -> `end_pin_state(Reason::Closed)`; else
    /// `toggle_pinned_by_key`. A document window keeps its page's Space unless prioritized
    /// (`src/shell/key_input.rs::pin_shortcut_is_the_pins_in_a_document`).
    /// WHY its own command: the answer depends on the file kind and settings, read in the loop.
    PinKey,
    /// Toggle play/pause of a standing video or sound (`pin_playback.rs::toggle_pinned_by_key`
    /// -> `toggle_the_player_on_screen`; kind via `pin_toggle_target`: `Video`/`NativeVideo` ->
    /// `toggle_pinned_playback`, `Audio` -> `toggle_pinned_audio`, other kinds no-op).
    /// Asked by `Space` in the pin window (`pinned_key_command`; converted to `PinKey` when Space
    /// is the pin key) and a focused bubble's Space (`pin_bubble.rs::bubble_space_command`:
    /// `TogglePlayback` for media kinds unless `Prioritize Shortcuts` is on, else `PinKey`).
    TogglePlayback,
    /// Step a pinned film to its next subtitle track (`T`, `pinned_key_command`).
    /// CONTRACT (`pin_playback.rs::step_pinned_subtitle`): only `MediaType::Video`; refuses
    /// `NativeVideo` and other kinds. mpv route: `mpv_ipc::cycle_subtitles` over its pipe (no
    /// number written down); if that fails or on FFmpeg's route: `next_subtitle` wraps the
    /// subtitle-relative index, writes `PinTransport::subtitle = Some(next)` BEFORE
    /// `restart_pinned_player(RestartReason::Subtitle)`, so the choice survives every relaunch
    /// (seek, subtitle, end, engine, sound — never a resize or gesture; `RestartReason`).
    NextSubtitle,
    /// `Page Up`: one screenful back in a focused text page (`text_caret::command_move` ->
    /// `ScreenUp`), else previous file (`step_pinned_file(-1)`).
    PageBack,
    /// `Page Down`: one screenful on in a focused text page, else next file (`step_pinned_file(1)`).
    PageOn,
    /// `Up`: one line up in a focused text page's caret (`text_caret::command_move`), else the
    /// playlist band's picked row (`pin_playlist::step_the_pick(-1)`) when the band is up, else
    /// the previous file (`step_pinned_file(-1)`). Same key, answer depends on page focus/band.
    CaretUp,
    /// `Down`: one line down in a focused text page, else band pick next row, else next file.
    CaretDown,
    /// `Home`: in a focused text page `LineStart` (`Ctrl`: `DocumentStart`) via
    /// `text_caret::command_move`; else the playlist band's first row
    /// (`pin_playlist::jump_the_pick(false)`) when the band is up; else jump the folder walk to
    /// the first file (`jump_pinned_file` — a jump, not a wrapping step: the file before the
    /// first is the last). Edge: page has focus but the caret did not consume (no held page or
    /// no visible lines) -> `step_pinned_file(-1)`.
    PageTop,
    /// `End`: same as `PageTop` for the end (`LineEnd`; `Ctrl`: `DocumentEnd`); else band's last
    /// row (`jump_the_pick(true)`), else jump the walk to the last file.
    PageBottom,

    /// `F3` / page menu `Find Next`: if the find bar is open, step its query
    /// (`text_find::note(FindEdit::Step(1))`); else
    /// `text_selection.rs::find_next_in_text_preview` selects the next occurrence of the page's
    /// non-empty selection.
    /// No-op without a page or selection.
    FindNext,
    /// `Return`: play the sound card band's picked row (`pin_playlist::play_the_pick`), which
    /// returns whether the band took the key. Askers: `Return` in a pinned window
    /// (`pinned_key_command`) and hook command 12 (`hook_pin_key_command`).
    /// CONTRACT: nothing to a window with no band up or no picked row; then, if the open key
    /// includes plain `Return` (`window_proc.rs::pin_open_includes_plain_enter`), falls through
    /// to `open_the_pinned_file` (one key, two answers; the band pick wins). The row is the
    /// *picked* one, never merely the hovered one.
    PlayRow,
    /// Hand the pin's file to its default app and ask for the pin's end
    /// (`pin_walk.rs::open_the_pinned_file`: `open_path_with_default_app` plus `note_pin_handed_off`
    /// and `request_pin_end`). Asked by the open key in the window procedure
    /// (`window_proc.rs::pin_open_key_presses`) for any spelling except plain `Return` (which
    /// arrives as `PlayRow` and falls through). A detached window swaps and ignores the end ask
    /// (`PIN_END_REQUESTED`), so it stays up over the opened program.
    OpenWithDefaultApp,
}

// `PinUp::commands` (`src/ui/preview_window/pin_window.rs`) holds the queue: `ask_pin` pushes
// (bounded `PIN_COMMANDS_MAX`, oldest dropped), `take_pin_commands` drains, `return_pin_commands`
// re-queues; `PinUp::end` empties it with the window.

/// Poisoned-`CONFIG` fallback for the three pin gates (`pin_enabled`, `pin_invocation_allowed`,
/// `cold_pin_invocation_allowed`) and `a_new_pins_document_is_full`: lock error -> `true` (stay
/// open, not silently disarmed). Other `CONFIG` readers here fall back to their own `DEFAULT_*`.
fn a_pin_gate_answers_true(read: impl FnOnce(&AppConfig) -> bool) -> bool {
    CONFIG.lock().map(|config| read(&config)).unwrap_or(true)
}

/// Raw persisted pin gate: `config.pin_enabled`; poisoned `CONFIG` -> `true`.
/// CALLER: `src/ui/preview_window/hover_film_host.rs::the_hover_film_is_kept_in_a_host` (keep a
/// hovered film in the host). Not the invocation gate: raising a pin also asks the preview mode
/// (`pin_invocation_allowed` = `AppConfig::pin_gate_allows()` =
/// `preview_mode.allows_pin() && pin_enabled`; cold press also asks
/// `cold_pin_invocation_allowed`).
pub fn pin_enabled() -> bool {
    a_pin_gate_answers_true(|config| config.pin_enabled)
}

/// Invocation gate: `AppConfig::pin_gate_allows()` = `preview_mode.allows_pin() && pin_enabled`;
/// poisoned `CONFIG` -> `true`. Callers in `src/ui/preview_window/event_loop.rs`: pin press road,
/// owed cold-promotion guard, and `PreviewMessage::PinChanged` ending a standing pin with
/// `Reason::SwitchedOff` when false (skipped when detached). Not asked by roads serving a pin or
/// hover already up (see `pin_enabled`).
pub(super) fn pin_invocation_allowed() -> bool {
    a_pin_gate_answers_true(|config| config.pin_gate_allows())
}

/// Cold-pin invocation gate: `AppConfig::cold_pin_gate_allows()` =
/// `preview_mode.allows_cold_pin() && pin_enabled`; poisoned `CONFIG` -> `true`.
/// `allows_cold_pin` is true only for `Both` and `PinOnly`; `HoverPromotion` and `HoverOnly`
/// refuse the cold press and the owed-promotion fallback (`event_loop.rs`).
pub(super) fn cold_pin_invocation_allowed() -> bool {
    a_pin_gate_answers_true(|config| config.cold_pin_gate_allows())
}

/// `Pin Mode → Shortcuts` mode in force: `AppConfig::pin_shortcuts_mode_in_force()` (`Global`
/// when legacy `pin_shortcuts_global_mode` is set, else `pin_shortcuts_mode`); poisoned `CONFIG`
/// -> `DEFAULT_PIN_SHORTCUTS_MODE` (`InFocusOnly`). Read at each press in `event_loop.rs`;
/// moving the answer under a standing pin changes its next press, not the current state.
pub(super) fn pin_shortcuts_mode() -> PinShortcutsMode {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_mode_in_force())
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_MODE)
}

/// Legacy `Pin Mode → Shortcuts → Global Mode` mirror reader (no production caller; runtime
/// reads `pin_shortcuts_mode`). CONTRACT: `pin_shortcuts_mode_in_force() == Global`; poisoned
/// `CONFIG` -> `DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE` (`false`).
#[allow(dead_code)]
pub(super) fn pin_shortcuts_global_mode() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_mode_in_force() == PinShortcutsMode::Global)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE)
}

/// Legacy `Pin Mode → Shortcuts → Explorer Only` mirror reader (no production caller).
/// CONTRACT: `pin_shortcuts_mode_in_force() == ExplorerOnly`; poisoned -> `false`.
#[allow(dead_code)]
pub(super) fn pin_shortcuts_explorer_only() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_mode_in_force() == PinShortcutsMode::ExplorerOnly)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY)
}

/// Legacy `Pin Mode → Shortcuts → In-Focus Only` mirror reader (no production caller; default
/// mode). CONTRACT: `pin_shortcuts_mode_in_force() == InFocusOnly`; poisoned -> `true`
/// (`DEFAULT_PIN_SHORTCUTS_MODE == InFocusOnly`).
#[allow(dead_code)]
pub(super) fn pin_shortcuts_in_focus_only() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_mode_in_force() == PinShortcutsMode::InFocusOnly)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_MODE == PinShortcutsMode::InFocusOnly)
}

/// `Pin Mode → Shortcuts → Affect Always On Top`: whether a shortcut mode also reaches an
/// always-on-top pin that does not hold the keyboard (`global_mode_reaches_the_pin`). Default
/// `true` (`DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP`); poisoned -> default.
pub(super) fn pin_shortcuts_global_mode_affect_always_on_top() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_global_mode_affect_always_on_top)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP)
}

/// Whether `mode` reaches a pin that does not hold the keyboard: `Global` always; `ExplorerOnly`
/// while a supported listing is in front
/// (`src/shell/window_classes.rs::the_foreground_is_explorer` ->
/// `src/app/seam.rs::a_listing_is_previewed`); `InFocusOnly` additionally needs
/// `follow_selection` (`Update Preview → Follow Selection`) and a focused item in the listing's
/// file view (`src/shell/explorer_hook/pin_watch.rs::listing_item_focused`; chrome/empty view
/// does not count). Then `global_mode_reaches_the_pin` applies the detached/always-on-top bounds.
pub(super) fn shortcut_reaches_the_pin(
    mode: PinShortcutsMode,
    explorer_focused: bool,
    follow_selection: bool,
    listing_item_focused: bool,
    detached: bool,
    always_on_top: bool,
    affect_always_on_top: bool,
) -> bool {
    let mode_reaches = match mode {
        PinShortcutsMode::Global => true,
        PinShortcutsMode::ExplorerOnly => explorer_focused,
        PinShortcutsMode::InFocusOnly => {
            explorer_focused && follow_selection && listing_item_focused
        }
    };
    global_mode_reaches_the_pin(mode_reaches, detached, always_on_top, affect_always_on_top)
}

/// `global_mode && !detached && (!always_on_top || affect_always_on_top)`: a detached window is
/// immune to shortcut reach; an always-on-top pin is reached only with `Affect Always On Top`.
/// WHY the rule is the whole of both immunities: the shortcut mode is the pin key's only reach
/// beyond the focused pin, so a refused press does nothing to the window (same as an unclaimed
/// key in the focused pin).
pub(super) fn global_mode_reaches_the_pin(
    global_mode: bool,
    detached: bool,
    always_on_top: bool,
    affect_always_on_top: bool,
) -> bool {
    global_mode && !detached && (!always_on_top || affect_always_on_top)
}

/// `Pin Mode → Out of Focus` setting: `Nothing` (default) leaves a pin standing when focus is
/// lost or the user works elsewhere; `Close` closes it (`a_pin_lost_the_focus` /
/// `a_press_elsewhere_closes_the_pin`, evaluated per tick in `event_loop.rs`). Poisoned `CONFIG`
/// -> `DEFAULT_PIN_OUT_OF_FOCUS` (`Nothing`). Read live each tick: changing it mid-pin affects
/// the next loss/press; a past one is not replayed (`pin_was_in_focus` resets and
/// `pin_presses_seen` advances every tick).
pub(super) fn pin_out_of_focus() -> PinOutOfFocus {
    CONFIG
        .lock()
        .map(|config| config.pin_out_of_focus)
        .unwrap_or(DEFAULT_PIN_OUT_OF_FOCUS)
}

/// `Pin Mode → Out of Focus → Affect Always On Top`: whether `Out of Focus → Close` also closes
/// an always-on-top pin. Default `false` (`DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP`);
/// poisoned -> default. Tray greys the row unless `Close` is selected (`src/shell/tray/menus.rs`).
/// Used by `a_pin_may_close_out_of_focus`.
pub(super) fn pin_out_of_focus_affect_always_on_top() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_out_of_focus_affect_always_on_top)
        .unwrap_or(DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP)
}

/// `close_when_out_of_focus && !detached && (!always_on_top || affect_always_on_top)`: whether
/// `Out of Focus → Close` reaches this pin at all. Detached windows are never closed by it;
/// always-on-top pins only with `Affect Always On Top`. Caller: `event_loop.rs` tick.
pub(super) fn a_pin_may_close_out_of_focus(
    close_when_out_of_focus: bool,
    detached: bool,
    always_on_top: bool,
    affect_always_on_top: bool,
) -> bool {
    close_when_out_of_focus && !detached && (!always_on_top || affect_always_on_top)
}

/// `reaches_the_pin && pinned && !collapsed && was_in_focus && !is_in_focus`: closes a standing
/// pin on focus loss. Focus means `a_window_of_ours(foreground)` (any window of this app or a
/// recorded player), tracked per tick as `pin_was_in_focus`.
/// WHY the `was_in_focus` edge, not `!is_in_focus` alone: a pin is taken up unfocused (hand
/// still in the listing; `pin_set_focusable`), so "not focused now" would close every new pin;
/// a press that lands elsewhere on a never-focused pin is
/// `a_press_elsewhere_closes_the_pin`. Collapsed pins are exempt (minimize is deliberate);
/// detached is excluded via `reaches_the_pin`.
pub(super) fn a_pin_lost_the_focus(
    reaches_the_pin: bool,
    pinned: bool,
    collapsed: bool,
    was_in_focus: bool,
    is_in_focus: bool,
) -> bool {
    reaches_the_pin && pinned && !collapsed && was_in_focus && !is_in_focus
}

/// `reaches_the_pin && pinned && !collapsed && pressed_elsewhere`: closes a standing pin when a
/// press lands outside every window of ours. `pressed_elsewhere` comes from `PRESSES_ELSEWHERE`
/// (`src/shell/wheel_input.rs::note_a_press_on` -> `src/app/seam.rs::note_a_press_elsewhere`: a
/// press not on this app's window, or over the pin's box while another window covers it); the
/// tick compares the count with its last seen value.
/// WHY needed beside focus loss: a pin taken up unfocused may never have held focus, so it has
/// none to lose; a click in the listing, another program or the desktop still leaves it.
/// Collapsed pins are exempt; detached/always-on-top bounds come in through `reaches_the_pin`.
pub(super) fn a_press_elsewhere_closes_the_pin(
    reaches_the_pin: bool,
    pinned: bool,
    collapsed: bool,
    pressed_elsewhere: bool,
) -> bool {
    reaches_the_pin && pinned && !collapsed && pressed_elsewhere
}

/// `Pin Mode → Shortcuts → Prioritize Shortcuts` (`config.pin_shortcuts_prioritize`, default
/// `false`; poisoned -> default). Off: a media pin's Space stays play/pause and a document
/// window keeps its page's Space. On: the pin key wins and closes the pin; conflicting Space is
/// disabled (`a_space_shortcut_is_in_charge_of`, `pin_key_closes_the_pin`,
/// `src/shell/key_input.rs::pin_shortcut_is_the_pins_in_a_document`). Read at the press by the
/// loop (`pin_geometry.rs`, `event_loop.rs`, `pin_bubble.rs`) and mirrored into the hook's
/// `PIN_SHORTCUTS_PRIORITIZE` atomic (`src/shell/key_input.rs`).
pub(super) fn pin_shortcuts_prioritize() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_prioritize)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_PRIORITIZE)
}

/// Whether a pinned window stays always on top: `config.pin_always_on_top`, except a detached
/// window with `Pin Mode → Always on Top → Shared Across Windows` off keeps its locally
/// remembered answer (`src/app/detach.rs::detached_always_on_top()` `Some(local)` from
/// `remember_the_detached_windows_always_on_top`); `None` falls back to the config value.
/// Called by `pin_always_on_top` and the config-reload diff in `event_loop.rs`.
pub(crate) fn pin_always_on_top_for(config: &crate::config::config::AppConfig) -> bool {
    if crate::app::detach::is_detached() && !config.pin_always_on_top_affect_detached_window {
        if let Some(local) = crate::app::detach::detached_always_on_top() {
            return local;
        }
    }
    config.pin_always_on_top
}

/// `pin_always_on_top_for` under `CONFIG`. Poisoned `CONFIG` falls back to this window's
/// remembered detached answer when detached, else `DEFAULT_PIN_ALWAYS_ON_TOP` (`true`).
pub fn pin_always_on_top() -> bool {
    CONFIG
        .lock()
        .map(|config| pin_always_on_top_for(&config))
        .unwrap_or_else(|_| {
            if crate::app::detach::is_detached() {
                crate::app::detach::detached_always_on_top().unwrap_or(DEFAULT_PIN_ALWAYS_ON_TOP)
            } else {
                DEFAULT_PIN_ALWAYS_ON_TOP
            }
        })
}

/// `Pin Mode → Always on Top → Shared Across Windows`
/// (`config.pin_always_on_top_affect_detached_window`): whether the tray setting also drives
/// detached windows. Default `false` (`DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW`);
/// poisoned -> default. Caller: `toggle_pin_always_on_top_from_the_pin`.
pub(crate) fn pin_always_on_top_affects_detached() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_always_on_top_affect_detached_window)
        .unwrap_or(DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW)
}

/// Toggle `Always on Top` from the caption's or sound card's button
/// (`src/ui/preview_window/pin_input.rs`). Detached window with `Shared Across Windows` off:
/// flips its local answer (`detach::remember_the_detached_windows_always_on_top(!pin_always_on_top())`)
/// and sends `PreviewMessage::PinChanged` via `refresh_pin()` so its own loop applies the
/// topmost change (`event_loop.rs::apply_pin_topmost_change`). Otherwise asks the tray to toggle
/// the setting (`TrayMessage::TogglePinAlwaysOnTop` ->
/// `src/shell/tray/commands/toggles.rs::toggle_pin_always_on_top`).
pub(super) fn toggle_pin_always_on_top_from_the_pin() {
    if crate::app::detach::is_detached() && !pin_always_on_top_affects_detached() {
        crate::app::detach::remember_the_detached_windows_always_on_top(!pin_always_on_top());
        refresh_pin();
        return;
    }
    crate::app::seam::send_tray(crate::app::seam::TrayMessage::TogglePinAlwaysOnTop);
}

/// `Pin Mode → QoL → Plain Right Click Navigates` (`config.pin_ctrl_right_click_menu`, default
/// `false`). False: right-click opens the pin menu. True: plain right-click navigates body zones
/// (`PreviousFile`/`NextFile`/`Maximize`) and `Ctrl`+right-click opens the menu; caption, sound
/// card, text pages and full-mode Chromium PDF stay the menu's
/// (`src/ui/preview_window/pin_menu.rs::pin_right_click_answer`). Caller: `window_proc.rs`
/// right-click arm. Poisoned -> default.
pub(super) fn pin_ctrl_right_click_menu() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_ctrl_right_click_menu)
        .unwrap_or(DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU)
}

/// Whether a standing pin's window belongs in the topmost band:
/// `pinned() && (pin_always_on_top() || PIN_FOLLOWING_BAND)`. Live read, no stored z-order
/// record. Callers: `band_place`, `show_pinned_window`, `put_pin_at_the_front`, mpv/ffplay
/// `WS_EX_TOPMOST` (`ffplay_window.rs`, `video_playback.rs`), WebView host
/// (`src/engines/webview_preview/host.rs`), resume band re-assert (`event_loop.rs`), press raise
/// (`pin_input.rs`).
/// WHY no front record: with `Always On Top` off the pin is an ordinary window; a record that
/// kept it topmost after resize/restore/`Win`+`D` would leave it over every app. The follow band
/// is latched by `put_pin_at_the_front` / `settle_the_following_band` and bounded by
/// `the_band_is_nobodys`; presses get only a one-shot raise (`put_pin_at_the_front`).
pub(crate) fn pin_holds_the_front() -> bool {
    pinned() && (pin_always_on_top() || PIN_FOLLOWING_BAND.load(Ordering::SeqCst))
}

/// Front/band hold gate: `pinned && !always_on_top && !collapsed && move_to_top`.
/// Callers: `hold_the_band_for_the_arrival` (arrival band hold) and `arm_pin_to_the_front`
/// (`PIN_FRONT_OWED`: take-up, pick, press behind pin, swap ready).
pub(super) fn a_pin_may_hold_the_front(
    pinned: bool,
    always_on_top: bool,
    collapsed: bool,
    move_to_top: bool,
) -> bool {
    pinned && !always_on_top && !collapsed && move_to_top
}

/// Take `PIN_BAND_HELD` for an arriving pin before its first show.
///
/// ORDER: called before `show_pinned_window` (which places the window from `band_place` and keeps
/// the band `PIN_BAND_HELD` holds); a hold taken after the show would leave the stand-in's first
/// frame in the ordinary band under the listing the press was made in.
/// CONTRACT: held only when `a_pin_may_hold_the_front(pinned(), pin_always_on_top(),
/// pin_is_collapsed(), pin_update_move_to_top())`; cleared by `take_the_band_and_give_it_back`,
/// `give_the_band_back` (called on the debt clocks by `keep_pin_at_the_front`), `lower_pinned_preview`
/// and the tick band repair in `src/ui/preview_window/event_loop.rs`.
pub(super) fn hold_the_band_for_the_arrival() {
    if !a_pin_may_hold_the_front(
        pinned(),
        pin_always_on_top(),
        pin_is_collapsed(),
        pin_update_move_to_top(),
    ) {
        return;
    }

    PIN_BAND_HELD.store(true, Ordering::SeqCst);
}

/// Whether a pin follows the listing it was picked in: `!pin_always_on_top() &&
/// pin_update_enabled() && pin_update_move_to_top()`; `pinned` and `collapsed` are applied by
/// `pin_holds_the_band_to_follow` (sole caller).
/// WHY separate from `PIN_FOLLOWS_THE_LISTING`: that seam fact is
/// `a_pin_follows_the_listings_picks` (`pin_up && updates && !detached`) and does not ask
/// `Always On Top` or `Move to Top`.
fn pin_follows_the_listing() -> bool {
    a_pin_follows_a_listing(
        pin_always_on_top(),
        pin_update_enabled(),
        pin_update_move_to_top(),
    )
}

/// CONTRACT: `!always_on_top && updates && move_to_top`.
/// WHY Always On Top excluded: its band is the setting's; returning true would give the tick a
/// following band to hand back that was never taken for a listing.
pub(super) fn a_pin_follows_a_listing(
    always_on_top: bool,
    updates: bool,
    move_to_top: bool,
) -> bool {
    !always_on_top && updates && move_to_top
}

/// Whether the window in front is one a pin may stand over: invalid, the pin itself
/// (`pinned_window`), this app or its current player (`foreground_is_ours`), the desktop
/// (`foreground_is_the_desktop`), or a listing: `the_front_is_a_listing` ->
/// `src/app/seam.rs::a_listing_is_previewed` (Explorer folders, browse dialogs, Everything,
/// Q-Dir, Arke, rustyfiles, GPUI apps, desktop icons). Caller: `pin_holds_the_band_to_follow`.
/// While the user works in a listing the pin follows, the window under their hands must not be
/// put over it.
fn the_pin_may_stand_over_the_front() -> bool {
    let front = unsafe { GetForegroundWindow() };

    front.is_invalid()
        || front == pinned_window()
        || unsafe { foreground_is_ours(front) }
        || unsafe { foreground_is_the_desktop(front) }
        || crate::shell::explorer_hook::the_front_is_a_listing()
}

/// Whether the pin may hold the topmost band for following a listing (not for the setting):
/// `pinned() && !collapsed && pin_follows_the_listing() && the_pin_may_stand_over_the_front()`
/// (see `a_following_pin_holds_the_band`). `PIN_FOLLOWING_BAND` latched from this makes
/// `pin_holds_the_front()` true and `band_place()` topmost.
///
/// WHY the band: a pick click activates the listing, and Everything shows a topmost
/// `tooltips_class32` popup over a row's text with no delay; without the band an
/// `Always On Top`-off pin drops behind them for a click and its pick raises it again (flash).
/// Asked at a stand-in raise (`put_pin_at_the_front`) and each tick (`settle_the_following_band`);
/// bounded by the press band clock (`the_band_is_nobodys`).
pub(super) fn pin_holds_the_band_to_follow() -> bool {
    pinned()
        && a_following_pin_holds_the_band(
            pin_is_collapsed(),
            pin_follows_the_listing(),
            the_pin_may_stand_over_the_front(),
        )
}

/// CONTRACT: `!collapsed && follows_a_listing && front_is_one_it_may_cover`; `pinned()` is
/// checked by `pin_holds_the_band_to_follow`. Factored out so tests can hand in the place
/// (a test process cannot choose the foreground).
pub(super) fn a_following_pin_holds_the_band(
    collapsed: bool,
    follows_a_listing: bool,
    front_is_one_it_may_cover: bool,
) -> bool {
    !collapsed && follows_a_listing && front_is_one_it_may_cover
}

/// Topmost band held for following a listing, as the last raise/tick decided it: set by
/// `put_pin_at_the_front` (stand-in raise) and `settle_the_following_band` while the rule and the
/// press band clock hold; cleared by `settle_the_following_band`'s release,
/// `lower_pinned_preview` (no-file press) and `forget_the_following_band` (pin end).
/// WHY a flag, not a fresh desktop question: every placement between press and next tick asks
/// `band_place`, and the foreground then still names the window the pending click is about to
/// replace (the listing's activation), so a live question would flip-flop against it.
pub(super) static PIN_FOLLOWING_BAND: AtomicBool = AtomicBool::new(false);

/// Clear `PIN_FOLLOWING_BAND` at pin end (`src/ui/preview_window/pin_window.rs::end_pin`).
/// INVARIANT: nothing of it outlives the pin: a stale flag makes the next pin's
/// `pin_holds_the_front()` true before any press decided it (an `Always On Top`-off pin over the
/// user's program).
pub(super) fn forget_the_following_band() {
    PIN_FOLLOWING_BAND.store(false, Ordering::SeqCst);
}

/// Tick settle for `PIN_FOLLOWING_BAND`: keep the band while the following rule holds and the
/// press band clock has not run out, else clear and release.
///
/// CONTRACT: sole caller is the tick (`src/ui/preview_window/event_loop.rs`), once per tick before
/// `keep_pin_at_the_front`. `!pinned()` clears the flag and returns. Keep:
/// `!is_detached() && pin_holds_the_band_to_follow() && !the_band_is_nobodys(debt, now)` -> store
/// true and return. Else, if `PIN_FOLLOWING_BAND.swap(false)` was true: return for
/// `Always On Top`/collapsed/invalid or non-topmost `pinned_window()`; else place `HWND_NOTOPMOST`,
/// set `place` = foreground unless it is invalid/==hwnd/ours/desktop/a listing
/// (`HWND::default()`), then `give_the_band_back(hwnd, place)`.
/// ORDER: the first `place_the_pin_in_the_band(hwnd, HWND_NOTOPMOST)` clears topmost and returns
/// the pair to the front of the ordinary band; `place` is traced ("following ended: the band goes
/// to …") and handed to `give_the_band_back`.
/// GOTCHA: because the pair is already out of the topmost band, `give_the_band_back` normally
/// returns at its own `!pin_is_its_own_window()` / `window_holds_the_topmost_band` guard after
/// clearing `PIN_BAND_HELD`; `place` only reaches `lower_pinned_preview` when the pair is still
/// topmost (a placement failed to drop the band) and `place` is a real window. Otherwise the release
/// leaves the pin at the front of the ordinary band; a no-file press (`lower_pinned_preview`) is
/// what puts it behind the user's window.
/// WHY the press clock, not the listing alone: a band held while the user works in a listing
/// would stand an `Always On Top`-off pin over other programs; a no-file press clears the flag in
/// `lower_pinned_preview`.
pub(super) unsafe fn settle_the_following_band(debt: Option<PinFrontOwed>, now: Instant) {
    if !pinned() {
        PIN_FOLLOWING_BAND.store(false, Ordering::SeqCst);
        return;
    }

    // Keep: a press still being answered (`!the_band_is_nobodys`) and the user in a place the pin
    // may cover; detach never holds a following band.
    if !crate::app::detach::is_detached()
        && pin_holds_the_band_to_follow()
        && !the_band_is_nobodys(debt, now)
    {
        PIN_FOLLOWING_BAND.store(true, Ordering::SeqCst);
        return;
    }

    if !PIN_FOLLOWING_BAND.swap(false, Ordering::SeqCst) {
        return;
    }

    // Setting owns the band, or the pin has no window: nothing to release.
    if pin_always_on_top() || pin_is_collapsed() {
        return;
    }

    // SAFETY: `pinned_window()` is this app's own pin window; the calls below only read its z-order
    // and place it. Release target: the pin's window while it actually holds the topmost band.
    let hwnd = pinned_window();
    if hwnd.is_invalid() || !unsafe { window_holds_the_topmost_band(hwnd) } {
        return;
    }

    let front = unsafe { GetForegroundWindow() };
    let place = if front.is_invalid()
        || front == hwnd
        || unsafe { foreground_is_ours(front) }
        || unsafe { foreground_is_the_desktop(front) }
        // A listing in front is no window to go behind: the pin stays at the front of the ordinary
        // band (`the_front_is_a_listing`). A press naming no file, not the clock, lowers it behind
        // the listing (`lower_pinned_preview`); PIN_RAISE_GRACE is 250 ms.
        || crate::shell::explorer_hook::the_front_is_a_listing()
    {
        HWND::default()
    } else {
        front
    };

    if pin_trace::wanted() {
        note_pin_trace!(
            "following ended: the band goes to {}",
            pin_trace::a_window_description(place)
        );
    }

    // Release for every pin kind: `place_the_pin_in_the_band(NOTOPMOST)` returns the pair/chrome to
    // the front of the ordinary band, then `give_the_band_back` clears `PIN_BAND_HELD` (its topmost
    // guard then returns unless the pair is somehow still topmost; see `band_place`).
    unsafe {
        pin_film_host::place_the_pin_in_the_band(hwnd, HWND_NOTOPMOST);
        give_the_band_back(hwnd, place);
    }
}

/// Band for placements that are not raises (`show_pinned_window`,
/// `src/ui/preview_window/paint.rs::show_at_the_wait`, drag in
/// `src/ui/preview_window/pin_drag.rs`, `src/ui/preview_window/pin_film_host.rs` placements,
/// `give_the_step_band_back`): `HWND_TOPMOST` iff `pin_holds_the_front()` (`pinned() &&
/// (pin_always_on_top() || PIN_FOLLOWING_BAND)`), `!pinned()` (hover preview), `PIN_BAND_HELD`
/// (press/arrival) or `PIN_STEP_BAND_HELD` (film step); else `HWND_NOTOPMOST`. `PIN_FRONT_OWED`
/// is not read here.
///
/// WHY one answer: a placement that picked its own band left an `Always On Top`-off pin topmost
/// with no flag to take it back. A held band (`PIN_BAND_HELD`, `PIN_STEP_BAND_HELD`) is asked
/// here so an install/show between press and click does not put the pin in the ordinary band
/// early (`PIN_BAND_HELD`; Explorer flash) or behind the program stepped from
/// (`PIN_STEP_BAND_HELD`).
pub(crate) fn band_place() -> HWND {
    if pin_holds_the_front()
        || !pinned()
        || PIN_BAND_HELD.load(Ordering::SeqCst)
        || PIN_STEP_BAND_HELD.load(Ordering::SeqCst)
    {
        HWND_TOPMOST
    } else {
        HWND_NOTOPMOST
    }
}

/// Place the pin's band after `Pin Mode → Always on Top` changes: `band_place()` on the pair via
/// `pin_film_host::place_the_pin_in_the_band`.
///
/// CONTRACT: `band == HWND_NOTOPMOST && pinned_window()` valid `&& GetForegroundWindow() != hwnd`
/// -> `take_the_band_and_give_it_back` (topmost then notopmost: front of the ordinary band, not
/// just under the foreground listing); otherwise one `place_the_pin_in_the_band(hwnd, band)`.
/// Caller: `src/ui/preview_window/event_loop.rs::apply_pin_topmost_change`; tested in
/// `src/ui/preview_window/tests/pin_film_host_window.rs`.
pub(super) unsafe fn place_the_pin_where_the_setting_names() {
    let hwnd = pinned_window();
    let band = band_place();
    note_pin_trace!(
        "setting names {:?}: pin {} caret in {} holds-band {}",
        band,
        pin_trace::window_name(hwnd),
        pin_trace::window_name(unsafe { GetForegroundWindow() }),
        unsafe { window_holds_the_topmost_band(hwnd) } as u8,
    );
    if band == HWND_NOTOPMOST && !hwnd.is_invalid() && unsafe { GetForegroundWindow() } != hwnd {
        unsafe { take_the_band_and_give_it_back(hwnd, "the setting named the ordinary band") };
    } else {
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, band) };
    }
}

/// After `Always on Top` turns off, restore a pin left behind the click to the front of the
/// ordinary band.
///
/// CONTRACT: no-op when `!pinned() || pin_always_on_top() || pin_is_collapsed()`, invalid
/// `pinned_window()`, foreground neither `hwnd`, a listing (`the_front_is_a_listing`) nor the
/// desktop (`foreground_is_the_desktop`), or `pin_stands_over(hwnd, front)` already true
/// (GOTCHA: true whenever `Move to Top` is off). Else `take_the_band_and_give_it_back(hwnd,
/// "the setting was turned off")`.
/// ORDER: called last by `src/ui/preview_window/event_loop.rs::apply_pin_topmost_change`, after
/// band placement, button-bit sync, sibling/film placement and repaint.
/// WHY: turning the row off (caption button or tray) moves the pin's band and caret; a front that
/// is still the pin, a listing or the desktop must not leave the pin behind that click. Anywhere
/// else the user chose the foreground, and a raise would cover their program.
pub(super) unsafe fn settle_the_pin_after_the_setting_moved() {
    if !pinned() || pin_always_on_top() || pin_is_collapsed() {
        return;
    }
    let hwnd = pinned_window();
    if hwnd.is_invalid() {
        return;
    }

    let front = unsafe { GetForegroundWindow() };
    let the_front_is_where_the_pin_stands = front == hwnd
        || crate::shell::explorer_hook::the_front_is_a_listing()
        || unsafe { foreground_is_the_desktop(front) };
    let stands_over_the_front = unsafe { pin_stands_over(hwnd, front) };
    note_pin_trace!(
        "settle after the setting moved: caret in {} stands-over {} raisable {}",
        pin_trace::window_name(front),
        stands_over_the_front as u8,
        the_front_is_where_the_pin_stands as u8,
    );

    if !the_front_is_where_the_pin_stands || stands_over_the_front {
        return;
    }
    unsafe { take_the_band_and_give_it_back(hwnd, "the setting was turned off") };
    note_pin_trace!(
        "settled: caret in {} stands-over {}",
        pin_trace::window_name(unsafe { GetForegroundWindow() }),
        unsafe { pin_stands_over(hwnd, GetForegroundWindow()) } as u8,
    );
}

/// Whether an appearing pin takes the topmost band for the moment:
/// `pin_is_its_own_window() && !pin_always_on_top() && !on_the_screen`.
///
/// CONTRACT: `show_pinned_window` calls `take_the_band_and_give_it_back` when true (places
/// `HWND_TOPMOST` then `HWND_NOTOPMOST`, unless `PIN_FOLLOWING_BAND` keeps the band). WHY: a
/// process without the foreground cannot raise with `HWND_TOP` (`put_pin_at_the_front`), and a
/// window appearing behind the listing is unseen. Asked only for a hidden/iconic window
/// (`on_the_screen = !the_pin_window_is_down(hwnd)`): repaint, drag and resize are not appearances.
pub(super) fn showing_takes_the_band_to_appear(on_the_screen: bool) -> bool {
    pin_is_its_own_window() && !pin_always_on_top() && !on_the_screen
}

/// Put a window over every other one and give the band straight back: the raise a window of this
/// app's is owed when it must come over the window holding the foreground.
///
/// CONTRACT: clears `PIN_BAND_HELD` first, always; if `PIN_FOLLOWING_BAND` is set places
/// `HWND_TOPMOST` and returns (band kept); else places `HWND_TOPMOST` then `HWND_NOTOPMOST` via
/// `pin_film_host::place_the_pin_in_the_band` (pair-aware). `HWND_TOP` is no way to the front for a
/// process not in the foreground (the call answers success, the window stays put); the flip lands
/// at the front of the ordinary band. Otherwise no hold survives, so the next click puts the pin
/// behind (`pin_holds_the_front`).
unsafe fn take_the_band_and_give_it_back(hwnd: HWND, why: &str) {
    // ORDER: clear `PIN_BAND_HELD` first, always: the hold this road answers is over whatever took
    // it, and a stale flag would make the next `band_place` topmost (see `PIN_BAND_HELD`).
    PIN_BAND_HELD.store(false, Ordering::SeqCst);

    // `PIN_FOLLOWING_BAND` keeps the topmost band: a listing activation or Everything's topmost
    // tooltip would cover an ordinary window a tick before the pick raises it
    // (`pin_holds_the_band_to_follow`, `raise_pinned_preview`).
    if PIN_FOLLOWING_BAND.load(Ordering::SeqCst) {
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST) };
        if pin_trace::wanted() {
            note_pin_trace!(
                "band kept: {why} the pin follows the listing the user is in, above={}",
                pin_trace::what_is_above(hwnd)
            );
        }
        return;
    }
    // Pair band, not this window's: `place_the_pin_in_the_band` moves both the host that holds
    // the band and the owned chrome, each placed and traced explicitly via
    // `place_pair_in_band_atomic` (`pin_film_host::place_the_pin_in_the_band`).
    unsafe {
        pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST);
        pin_film_host::place_the_pin_in_the_band(hwnd, HWND_NOTOPMOST);
    }

    // Trace after both writes: a flip is the one road that can put the pin somewhere the user did
    // not, and `pin_trace::what_is_above` names what it landed under.
    if pin_trace::wanted() {
        note_pin_trace!(
            "band taken and given back: {why} above={}",
            pin_trace::what_is_above(hwnd)
        );
    }
}

/// Front owed: set by `arm_pin_to_the_front` when `a_pin_may_hold_the_front` holds (take-up, pick,
/// press behind the pin, swap ready). Cleared by `lower_pinned_preview` (press naming no file),
/// when `Always On Top` is on or `Move to Top` off (`src/ui/preview_window/event_loop.rs`'s
/// `PinChanged` arm and `apply_config_reload_diff`), and by
/// `src/ui/preview_window/pin_window.rs::stand_pin` in tests.
///
/// WHY a flag, not the window's band: `arm_pin_to_the_front` runs before the pick file is read and
/// before the raise; the band at that moment says what the last click left, not what this one owes.
/// Read by `keep_pin_at_the_front`: `false` drops the debt and calls `give_the_band_back`.
pub(super) static PIN_FRONT_OWED: AtomicBool = AtomicBool::new(false);

/// Whether the standing pin holds its documents whole in Chromium's viewer: the pin's own mode,
/// not the setting. Written at every take-up (`begin_a_take_up`) and reset to the configured
/// default at pin end (`forget_the_pins_document_mode`).
/// Mode chosen in order: a repin's ask (`PIN_FULL_MODE_NEXT`), else the standing pin's own (swap),
/// else `AppConfig::pinned_document_starts_full` (`Preview Settings → Document → Pin Mode → Full
/// Mode`, with the solo-pin-mode gate).
///
/// INVARIANT: a setting row moved while a pin stands writes nothing here: every standing pin
/// (this process or a detached window) keeps its mode and viewer until it ends; the pin menu or
/// caption row switches one pin through `src/ui/preview_window/pin_bubble.rs::switch_document_mode`
/// (repin).
/// One pin per process, so this is one process-wide atomic; read through
/// `the_pinned_document_is_full`, the one question every place/paint/load road asks.
pub(super) static PIN_DOCUMENT_FULL: AtomicBool = AtomicBool::new(true);

/// Whether a new document pin starts in Full Mode: `AppConfig::pinned_document_starts_full` =
/// `pdf_full_mode && (solo_pin_mode || !only_a_hand_invoked_pin_is_available())`.
/// CONTRACT (poisoned `CONFIG` lock): `a_pin_gate_answers_true` returns `true`.
fn a_new_pins_document_is_full() -> bool {
    a_pin_gate_answers_true(|config| config.pinned_document_starts_full())
}

/// One-shot document mode for the next take-up: set by `note_the_next_pins_document_mode`,
/// consumed by `begin_a_take_up` (`Option::take`), cleared by `clear_the_next_pins_document_mode`.
/// INVARIANT: noted only at the tick that promotes, never earlier — an ordinary pin taken up
/// between a repin's end and its promotion must not consume the repin's mode (repin settle in
/// `src/ui/preview_window/event_loop.rs`).
pub(super) static PIN_FULL_MODE_NEXT: Mutex<Option<bool>> = Mutex::new(None);

/// The standing pin's document mode: `PIN_DOCUMENT_FULL.load(Acquire)`, no lock.
///
/// WHY no lock: read from paint/menu paths that may already hold the pin lock and from load
/// code holding `CURRENT_MEDIA`; taking `PIN_STATE` here could deadlock. Written at take-up
/// (`begin_a_take_up`) before the take-up's paint/load asks it.
/// CONTRACT: callers asking about a pin not yet standing use `the_take_ups_document_mode` (which
/// falls back to `the_next_take_ups_document_mode`); the viewer thread's file walk has no pin and
/// receives the mode as `full` in `src/engines/pdf_viewer.rs::open`.
pub(super) fn the_pinned_document_is_full() -> bool {
    PIN_DOCUMENT_FULL.load(Ordering::Acquire)
}

/// Document mode a take-up in flight starts in: `the_pinned_document_is_full()` when `pinned()`
/// (a swap keeps the standing pin's mode), else `the_next_take_ups_document_mode()` (repin ask or
/// default). Asked while a pin is being built before `PIN_DOCUMENT_FULL` is written:
/// `PreviewMessage::Pin` placeholder swap in `src/ui/preview_window/event_loop.rs`, and cold-pin
/// anticipation (`src/ui/preview_window/pin_install.rs::{a_cold_pins_kind_of, a_cold_pins_box_of}`).
pub(super) fn the_take_ups_document_mode() -> bool {
    if pinned() {
        the_pinned_document_is_full()
    } else {
        the_next_take_ups_document_mode()
    }
}

/// Next take-up's document mode without consuming it: `PIN_FULL_MODE_NEXT` if `Some`, else
/// `a_new_pins_document_is_full()` (also the fallback when the mutex is poisoned).
pub(super) fn the_next_take_ups_document_mode() -> bool {
    PIN_FULL_MODE_NEXT
        .lock()
        .ok()
        .and_then(|next| *next)
        .unwrap_or_else(a_new_pins_document_is_full)
}

/// Write `PIN_DOCUMENT_FULL` (Release). Callers: `begin_a_take_up`,
/// `forget_the_pins_document_mode`, and tests. A setting row moved while a pin stands writes
/// nothing here: the setting is read only at the next take-up or pin end.
pub(crate) fn set_the_pins_document_full(full: bool) {
    PIN_DOCUMENT_FULL.store(full, Ordering::Release);
}

/// Reset `PIN_DOCUMENT_FULL` to the new-pin default at pin end
/// (`src/ui/preview_window/pin_window.rs::end_pin`), beside `publish_pin_up(false)`.
///
/// ORDER: repin-safe: a repin ends the pin first and notes its next mode later, at promotion,
/// into `PIN_FULL_MODE_NEXT` (`begin_a_take_up` takes it); this reset touches neither that note
/// nor a standing pin, so it cannot overwrite an owed mode. A swap's second take-up has no end
/// between its two take-ups, so the standing pin's mode carries (`begin_a_take_up`).
pub(super) fn forget_the_pins_document_mode() {
    set_the_pins_document_full(a_new_pins_document_is_full());
}

/// Set the one-shot mode for the next take-up: a repin
/// (`src/ui/preview_window/pin_bubble.rs::switch_document_mode`) whose pin is ended and re-promoted
/// in the other mode; called from the repin settle in `src/ui/preview_window/event_loop.rs`.
pub(super) fn note_the_next_pins_document_mode(full: bool) {
    if let Ok(mut next) = PIN_FULL_MODE_NEXT.lock() {
        *next = Some(full);
    }
}

/// Drop a mode noted for a take-up that is not made (custom preset claims the file, pin ended or
/// cold press refused before take-up, cold take-up refused for no shape), so the next pin starts
/// in the configured default (`PIN_FULL_MODE_NEXT`). Callers:
/// `src/ui/preview_window/event_loop.rs` and `src/ui/preview_window/pin_install.rs::take_up_a_cold_pin`.
pub(super) fn clear_the_next_pins_document_mode() {
    if let Ok(mut next) = PIN_FULL_MODE_NEXT.lock() {
        *next = None;
    }
}

/// Start a take-up: write `PIN_DOCUMENT_FULL` from, in order: `PIN_FULL_MODE_NEXT.take()` (a
/// repin's ask, consumed once); else if `pinned()`, `the_pinned_document_is_full()` (a swap keeps
/// the standing pin's mode); else `a_new_pins_document_is_full()`.
///
/// WHY keep the standing pin's mode on a swap: `install_pinned_media` queues a second
/// `PreviewMessage::Pin` take-up for the installed file with nothing noted (a repin's ask was
/// consumed by the first take-up). Re-reading the setting would undo the pin's switched mode on
/// its next swap: a full-mode pin back to single page under its `a_documents_media`, or a
/// preview-mode pin to full. Setting rows moved under a standing pin write nothing
/// (`PIN_DOCUMENT_FULL`).
pub(super) fn begin_a_take_up() {
    let noted = PIN_FULL_MODE_NEXT
        .lock()
        .ok()
        .and_then(|mut next| next.take());
    let full = match noted {
        Some(full) => full,
        None if pinned() => the_pinned_document_is_full(),
        None => a_new_pins_document_is_full(),
    };
    set_the_pins_document_full(full);
}

/// Topmost band held across a press/pick or an arrival: set by `raise_pinned_preview`
/// (own-window `keep_the_band`) and `hold_the_band_for_the_arrival`; read by `band_place`,
/// `show_pinned_window` and `keep_pin_at_the_front`; cleared first in
/// `take_the_band_and_give_it_back` and `give_the_band_back`, in `lower_pinned_preview`, and by
/// the tick band repair in `src/ui/preview_window/event_loop.rs` when the debt's band clock ends.
///
/// WHY a flag, not a window look (same reason as `PIN_FRONT_OWED`): the hold outlives the call
/// that took it across the pick's install (read, decode, show); a placement answered from the
/// setting alone would put the pin back in the ordinary band before the click that picked the file
/// is activated over it (Explorer flash on click; arrow walks carry no press and hold nothing).
pub(super) static PIN_BAND_HELD: AtomicBool = AtomicBool::new(false);

/// How long a player's foreground hand-back request stays valid.
/// UNIT: seconds; `VIDEO_START_WAIT_SECS` (10 s), the longest a player's launch is waited for
/// (`src/ui/preview_window/pin_film_host.rs::settle_pin_handover`). Read by
/// `a_front_request_is_young_enough` via `the_hand_back_is_still_wanted` ->
/// `give_the_foreground_back_from`.
/// WHY bound: a player's window is styled for the whole film; a hand-back long after the launch
/// would undo whatever the user has done since.
pub(super) const A_FRONT_REQUEST_IS_WANTED_FOR: Duration =
    Duration::from_secs(VIDEO_START_WAIT_SECS);

/// Whether a foreground-request record is young enough to act on:
/// `now.saturating_duration_since(asked) < A_FRONT_REQUEST_IS_WANTED_FOR` (strictly inside the
/// bound; a wait that reached it has ended). Caller: `the_hand_back_is_still_wanted` ->
/// `give_the_foreground_back_from`.
pub(super) fn a_front_request_is_young_enough(asked: Instant, now: Instant) -> bool {
    now.saturating_duration_since(asked) < A_FRONT_REQUEST_IS_WANTED_FOR
}

/// Topmost band held while one film steps to the next: set by `hold_the_band_for_the_step` when
/// the outgoing picture is still on the pin and the incoming player is spawned; cleared by
/// `give_the_step_band_back` when the new source takes the picture, spawn fails or the film host
/// is torn down, and by `settle_the_step_band_hold` after `VIDEO_START_WAIT_SECS`.
/// WHY: a non-Always-On-Top pin is an ordinary window; the outgoing frame stays the picture until
/// the incoming player draws, and a program raised in that gap would cover the swap.
/// `band_place` reads the flag so every placement honours the hold, not only each raise.
pub(super) static PIN_STEP_BAND_HELD: AtomicBool = AtomicBool::new(false);

/// When the step hold was taken (`None` outside a hold); `settle_the_step_band_hold` releases a
/// hold that never saw a picture change after `VIDEO_START_WAIT_SECS` (10 s).
static PIN_STEP_BAND_SINCE: Mutex<Option<Instant>> = Mutex::new(None);

/// Test hook: whether `PIN_STEP_BAND_HELD` is set.
#[cfg(test)]
pub(super) fn the_step_band_is_held() -> bool {
    PIN_STEP_BAND_HELD.load(Ordering::SeqCst)
}

/// Take the topmost band for a film step: records the start time in `PIN_STEP_BAND_SINCE`, sets
/// `PIN_STEP_BAND_HELD`, then places `real_pin_window()` topmost
/// (`pin_film_host::place_the_pin_in_the_band`).
///
/// CONTRACT: no-op unless `pinned() && !pin_always_on_top() && !pin_is_collapsed()`. Caller
/// `src/ui/preview_window/video_playback.rs::start_mpv_video_playback` has already checked that
/// the host is drawing or the cover stands (`the_host_is_drawing`, `the_cover_stands`).
pub(super) unsafe fn hold_the_band_for_the_step() {
    if !pinned() || pin_always_on_top() || pin_is_collapsed() {
        return;
    }

    if let Ok(mut since) = PIN_STEP_BAND_SINCE.lock() {
        *since = Some(Instant::now());
    }
    PIN_STEP_BAND_HELD.store(true, Ordering::SeqCst);

    if let Some(pin) = pin_real_window::real_pin_window() {
        unsafe { pin_film_host::place_the_pin_in_the_band(pin, HWND_TOPMOST) };
    }
}

/// Clear `PIN_STEP_BAND_HELD` and `PIN_STEP_BAND_SINCE`, then restore the band by asking
/// `band_place()` (a press/arrival hold or `PIN_FOLLOWING_BAND` still wins) through
/// `pin_film_host::place_the_pin_in_the_band` on `real_pin_window()`.
///
/// CONTRACT: no-op when the flag was clear; after clearing, no-op when `!pinned()` or
/// `pin_always_on_top()` (setting's band) or no real pin window. Callers: spawn failure
/// (`src/ui/preview_window/video_playback.rs`, `src/ui/preview_window/pin_install.rs`), source
/// adopted (`src/ui/preview_window/pin_film_thumbnail.rs::adopt_the_source`),
/// `pin_film_host::take_down_the_pin_film_host`, and `settle_the_step_band_hold`.
pub(super) unsafe fn give_the_step_band_back() {
    if !PIN_STEP_BAND_HELD.swap(false, Ordering::SeqCst) {
        return;
    }
    if let Ok(mut since) = PIN_STEP_BAND_SINCE.lock() {
        *since = None;
    }
    if !pinned() || pin_always_on_top() {
        return;
    }
    if let Some(pin) = pin_real_window::real_pin_window() {
        unsafe { pin_film_host::place_the_pin_in_the_band(pin, band_place()) };
    }
}

/// Release a step hold that outlived the player-start bound: no-op while `PIN_STEP_BAND_HELD` is
/// clear or `PIN_STEP_BAND_SINCE` is missing, or while `since.elapsed() < VIDEO_START_WAIT_SECS`
/// (10 s); past it traces and calls `give_the_step_band_back`. Caller: preview loop tick in
/// `src/ui/preview_window/event_loop.rs`.
pub(super) unsafe fn settle_the_step_band_hold() {
    if !PIN_STEP_BAND_HELD.load(Ordering::SeqCst) {
        return;
    }
    let Some(since) = PIN_STEP_BAND_SINCE.lock().ok().and_then(|since| *since) else {
        return;
    };
    if since.elapsed() < Duration::from_secs(VIDEO_START_WAIT_SECS) {
        return;
    }
    note_pin_trace!(
        "step band released: no picture changed hands in {}ms",
        since.elapsed().as_millis()
    );
    unsafe { give_the_step_band_back() };
}

/// Set `PIN_FRONT_OWED` when `a_pin_may_hold_the_front(pinned(), pin_always_on_top(),
/// pin_is_collapsed(), pin_update_move_to_top())` holds; else no-op.
/// Callers: `src/ui/preview_window/event_loop.rs` (`PinUpdate`, `PinPress`, swap-ready, take-up)
/// and `src/ui/preview_window/pin_install.rs::take_up_a_cold_pin`.
/// GOTCHA: `Always On Top` owes nothing (band is the setting's), `Move to Top` off means no raise
/// is owed, and a collapsed pin has no window (`bring_a_put_away_pin_back` restores it and raises
/// through `raise_pinned_preview`); a restore does not arm this.
pub(super) fn arm_pin_to_the_front() {
    if !a_pin_may_hold_the_front(
        pinned(),
        pin_always_on_top(),
        pin_is_collapsed(),
        pin_update_move_to_top(),
    ) {
        return;
    }

    PIN_FRONT_OWED.store(true, Ordering::SeqCst);
}

/// Whether `hwnd` is a live window currently in the topmost band:
/// `!hwnd.is_invalid() && GetWindowLongPtrW(hwnd, GWL_EXSTYLE) & WS_EX_TOPMOST != 0`.
/// WHY read the window, not a flag: the band can be entered without `PIN_FRONT_OWED` and lost by
/// roads that clear nothing here; demotions and keep-band checks must see the real state.
pub(super) unsafe fn window_holds_the_topmost_band(hwnd: HWND) -> bool {
    !hwnd.is_invalid() && GetWindowLongPtrW(hwnd, GWL_EXSTYLE) & WS_EX_TOPMOST.0 as isize != 0
}

/// `Pin Mode → Update Preview → Follow Selection` (`config.pin_update_enabled`, fallback
/// `DEFAULT_PIN_UPDATE_ENABLED`). Read by the pick road
/// (`src/ui/preview_window/requests.rs::update_pinned_preview`, called from
/// `src/shell/explorer_hook/pin_watch.rs`) and by the preview loop
/// (`src/ui/preview_window/event_loop.rs`, `pin_follows_the_listing`,
/// `an_update_brings_a_put_away_pin_back`); the hook process's own config snapshot mirrors it.
pub(super) fn pin_update_enabled() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_update_enabled)
        .unwrap_or(DEFAULT_PIN_UPDATE_ENABLED)
}

/// `Pin Mode → Update Preview → Move to Top` (`config.pin_update_move_to_top`, fallback
/// `DEFAULT_PIN_UPDATE_MOVE_TO_TOP`). Gates `raise_pinned_preview`, `hold_the_band_for_the_arrival`
/// and `arm_pin_to_the_front` (via `a_pin_may_hold_the_front`), `pin_follows_the_listing`,
/// `an_update_brings_a_put_away_pin_back` and `pin_stands_over`.
pub(super) fn pin_update_move_to_top() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(DEFAULT_PIN_UPDATE_MOVE_TO_TOP)
}

/// CONTRACT: `pin_up && updates && !detached`; `detached` is `crate::app::detach::is_detached()`
/// (a detached viewer follows no listing). `Move to Top` is deliberately not asked: that row
/// governs the raise an update owes, not whether the pin follows picks; with it off a press in the
/// listing is still a pick, not a press behind the pin (see `the_pick_road_answers`).
/// Published each tick as `app::seam::PIN_FOLLOWS_THE_LISTING` (`src/ui/preview_window/event_loop.rs`).
pub(super) fn a_pin_follows_the_listings_picks(
    pin_up: bool,
    updates: bool,
    detached: bool,
) -> bool {
    pin_up && updates && !detached
}

/// `Preview Settings → Video → Pin Mode → Pause on Minimize` (`config.pin_pause_video`, fallback
/// `DEFAULT_PIN_PAUSE_VIDEO`). Read each tick by `settle_bubble_playback` for a collapsed pin and
/// by the bubble menu mark (`bubble_pause_on_minimize`).
pub(super) fn pin_pause_video() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_pause_video)
        .unwrap_or(DEFAULT_PIN_PAUSE_VIDEO)
}

/// `Preview Settings → Audio → Pin Mode → Pause on Minimize` (`config.pin_pause_audio`, fallback
/// `DEFAULT_PIN_PAUSE_AUDIO`), read beside `pin_pause_video` in `settle_bubble_playback` and the
/// bubble menu mark.
pub(super) fn pin_pause_audio() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_pause_audio)
        .unwrap_or(DEFAULT_PIN_PAUSE_AUDIO)
}

/// `config.pin_double_click_center` (fallback `DEFAULT_PIN_DOUBLE_CLICK_CENTER`): a double-click
/// on a pinned window centres it on its screen. Read when the second press of a pair arrives
/// (`src/ui/preview_window/pin_input.rs::press_carries_the_pin`), so a switch moved while a pin
/// is up answers the next double-click, not the next pin.
pub(super) fn pin_double_click_center() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_double_click_center)
        .unwrap_or(DEFAULT_PIN_DOUBLE_CLICK_CENTER)
}

/// `config.pin_double_click_reset_size` (fallback `DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE`): when
/// `pin_double_click_center` also holds, the double-click asks `PinCommand::ResetSize` (scaling
/// fit + centre) instead of only centring (`src/ui/preview_window/pin_input.rs::press_carries_the_pin`).
pub(super) fn pin_double_click_reset_size() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_double_click_reset_size)
        .unwrap_or(DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE)
}

/// Where the minimize button puts a pin: `Bubble` (round desktop bubble) or `Taskbar` (app's own
/// taskbar button) — `config.pin_minimize_to`, fallback `DEFAULT_PIN_MINIMIZE_TO`, row
/// `Pin Mode → Minimize → To Bubble` / `To Taskbar`. Read at the minimize press (`collapse_pin`)
/// and to mark the bubble menu (`bubble_menu_chrome_rows`), not every tick: a switch moved while a
/// pin is away applies to the next minimize.
pub(super) fn pin_minimize_to() -> PinMinimizeTo {
    CONFIG
        .lock()
        .map(|config| config.pin_minimize_to)
        .unwrap_or(DEFAULT_PIN_MINIMIZE_TO)
}

/// Log on `RHP_SEAM_TRACE` that a pin-key press was refused and why (`seam: pin key: nothing
/// pinned — <reason>`).
/// GOTCHA: a press the loop never took logs nothing, so absence points at the hook/chord; a press
/// it took and refused logs one line here from `pin_what_is_on_screen`'s gates. `src/main.rs` logs
/// `shell::key_input::pin_key_is_bound` at start-up when `RHP_SEAM_TRACE` is set (the mouse half is
/// bound only when `refresh` ran).
fn note_the_pin_key_decided_nothing(reason: &str) {
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: pin key: nothing pinned — {reason}");
    }
}

/// How long an owed promotion waits for its hover to settle before the cold fallback is taken
/// while nothing still waits (`owed_promotion_fallback_due`; calls from
/// `src/ui/preview_window/event_loop.rs`).
/// UNIT: 750 ms = 3 × default `spinner_delay_ms` (250 ms, `DEFAULT_SPINNER_DELAY_MS`), fixed, not
/// read from config. A merely slow hover is promoted off its own frame, never hurried cold.
pub(super) const OWED_PROMOTION_GRACE: Duration = Duration::from_millis(750);

/// Hard bound on an owed promotion: past it the cold fallback is taken whatever still says a
/// wait is running, so no wedged pending/measure/page state can keep an owed promotion — and the
/// pin-key press it gates — standing for the rest of the run.
/// UNIT: 60 s; greater than the grace (750 ms) and `OFFICE_RENDER_WAIT_SECS` (25 s,
/// `src/ui/preview_window/media_data.rs`). At the deadline the cold road loads the file itself at
/// the pin's size; in a mode with no cold road (`!cold_pin_invocation_allowed`) the owed ask is
/// dropped, freeing the next press.
pub(super) const OWED_PROMOTION_HARD_DEADLINE: Duration = Duration::from_secs(60);

/// Whether an owed promotion falls back to the cold road now.
///
/// CONTRACT: `true` iff `elapsed > OWED_PROMOTION_HARD_DEADLINE` (whatever is still waiting), or
/// `elapsed > OWED_PROMOTION_GRACE && grace_clear`. `grace_clear` is the caller's "nothing waits":
/// the show is not the owed file && `pending_load.is_none()` && `!measure_waiting(owed_path)` &&
/// `!page_is_on_the_way(owed_path)`.
/// WHY deadline: each `grace_clear` predicate is another road's state and can wedge (load never
/// lands, measure never ends, page forever on the way); without the hard bound the owed ask gates
/// every later press. The loop asks this as an `else if` after its settled check, not behind it,
/// so a hover settled on another file still reaches the deadline.
/// XREF: `src/ui/preview_window/event_loop.rs` (`repin_owed` / `cold_promote_owed` blocks); test
/// `src/ui/preview_window/tests/pin_keys.rs::an_owed_promotion_falls_back_at_its_deadline_whatever_still_says_waiting`.
pub(super) fn owed_promotion_fallback_due(elapsed: Duration, grace_clear: bool) -> bool {
    elapsed > OWED_PROMOTION_HARD_DEADLINE || (elapsed > OWED_PROMOTION_GRACE && grace_clear)
}

/// Drop both owed promotions at once, answering whether either stood: a fresh pin-key press
/// superseding the ask that gates it.
///
/// CONTRACT: takes both `Option`s (`Option<C>` cold-press promotion, `Option<R>` repin) and returns
/// whether either was `Some`; both are cleared.
/// WHY: the press has already been drained when this is asked. Keeping the old ask would spend the
/// press on nothing and leave its gate standing for the next press, which is how one wedged ask ate
/// every later press. Clearing both lets the press be answered afresh (re-owed off what is on
/// screen, or a new synthetic hover + promotion in the cold-press arm), bounded by the same hard
/// deadline. Generic because both shapes are the loop's locals: `ColdPromoteOwed =
/// Option<(PathBuf, Instant, Option<bool>)>` and `Option<(PathBuf, Instant, bool)>` (repin).
/// XREF: callers `src/ui/preview_window/event_loop.rs`; test
/// `src/ui/preview_window/tests/pin_keys.rs::a_fresh_press_supersedes_an_owed_promotion_of_either_road`.
pub(super) fn supersede_owed_promotions<C, R>(
    cold_promote_owed: &mut Option<C>,
    repin_owed: &mut Option<R>,
) -> bool {
    let cold_taken = cold_promote_owed.take().is_some();
    let repin_taken = repin_owed.take().is_some();
    cold_taken || repin_taken
}

/// The pin a key press asks for if there is anything on screen to pin: the file the preview is of
/// and the box it occupies at this moment.
///
/// CONTRACT: `None` when `pending.is_some()`, `awaiting_first_frame`, no `show_path`, the screen is
/// not settled (`pin_screen_is_settled` with `engine_draws`), or `preview_screen_rect()` is `None`
/// (last case silent; the other gates log via `note_the_pin_key_decided_nothing`). Else
/// `Some(PreviewMessage::Pin { path, rect, arriving: true })`.
/// WHY no spinner/load: a spinner is a promise, not a preview; a pin taken on it would stand over
/// an unread file and nothing in the pin machinery would take it down.
/// Callers: loop press arm and owed-promotion blocks in `src/ui/preview_window/event_loop.rs`.
pub(super) fn pin_what_is_on_screen(
    current_show: &Option<PreviewMessage>,
    pending: Option<&PendingLoad>,
    awaiting_first_frame: bool,
) -> Option<PreviewMessage> {
    if pending.is_some() {
        note_the_pin_key_decided_nothing("a load is in hand");
        return None;
    }

    // GOTCHA: a media-engine video is loaded before its first frame decodes; until then the window
    // holds the spinner (or the hover before it) at the wait's own box. Pinning that takes the pin
    // up at the spinner's corner over the pointer instead of at the box the video was laid out in
    // (`FirstFrameWait`, `src/ui/preview_window/video_playback.rs`).
    if awaiting_first_frame {
        note_the_pin_key_decided_nothing("a first frame is still coming");
        return None;
    }

    let Some(path) = current_show.as_ref().and_then(show_path).cloned() else {
        note_the_pin_key_decided_nothing("no preview on screen");
        return None;
    };

    // The three WebView kinds (`Vector`, `Fonts`, `Text` — `engine_kind_of` in
    // `src/ui/preview_window/engine_render.rs`) are settled by the engine, not the media slot.
    // `showing_path` matches only once the document is actually up; until then the slot holds
    // nothing or the spinner that stood in for it, so `pin_screen_is_settled` stays false.
    let engine_draws = engine_kind_of(&path).is_some()
        && webview_preview::showing_path().as_deref() == Some(path.as_path());
    if !pin_screen_is_settled(current_media_type(), engine_draws) {
        note_the_pin_key_decided_nothing("the screen is not settled");
        return None;
    }

    let rect = preview_screen_rect()?;
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: pin key: pinning {}", pin_trace::path_name(&path));
    }
    note_pin_trace!(
        "pin key: {} hover rect {}",
        pin_trace::path_name(&path),
        pin_trace::a_box(rect)
    );
    Some(PreviewMessage::Pin {
        path,
        rect,
        // The pin key's own request is the pin arriving: no pin is up yet because this file is the
        // one it comes up on (`the_pin_takes_the_file_up`).
        arriving: true,
    })
}

/// Whether an install request is one this window still takes up: `arriving || pinned()`.
///
/// CONTRACT: `arriving == true` is the pin key's own file — the pin arriving with no pin standing,
/// because the take-up is what puts the pin up. Every other install (`arriving == false`) steps onto
/// a pin that is up and is refused when `pinned()` is false: the pin can end between pick and
/// install (the watchdog ends a hung pin from its own thread, `Reason::Hung`,
/// `src/ui/preview_window/tick.rs::spawn_pin_watchdog`), and the state-writing take-up must not
/// re-create a pin that belongs to no window.
/// XREF: caller `src/ui/preview_window/event_loop.rs` `PreviewMessage::Pin` arm; test
/// `src/ui/preview_window/tests/pin_keys.rs::the_file_the_pin_key_asks_for_is_taken_up_with_no_pin_standing`.
pub(super) fn the_pin_takes_the_file_up(arriving: bool) -> bool {
    arriving || pinned()
}

/// Whether what is on screen is a preview rather than a promise: `engine_draws` (the engine says
/// it is showing this file) or `media.is_some_and(|kind| !kind.is_loading())`.
///
/// CONTRACT: `engine_draws` wins even when the media slot is `None` or still `Loading` — nothing of
/// this app's goes on screen behind a document, specimen or engine-drawn HTML, and the page's
/// landing clears `pending_load` without touching the media slot. Asking the media alone once left
/// the pin key dead over every engine-drawn file.
/// GOTCHA: `webview_preview::showing_path` (`src/engines/webview_preview/api.rs`, published by
/// `Host::show` only after `Arrival::Arrived`) names a file only once its document is really up; a
/// starting browser, an unlanded page and a failed navigation leave `None` or another file.
/// Caller: `pin_what_is_on_screen`; test
/// `src/ui/preview_window/tests/pin_keys.rs::what_is_on_screen_is_settled_by_the_engine_as_well_as_by_the_media`.
pub(super) fn pin_screen_is_settled(media: Option<MediaType>, engine_draws: bool) -> bool {
    if engine_draws {
        return true;
    }

    media.is_some_and(|kind| !kind.is_loading())
}

/// Take the pin down from the loop's own tick and return the `PreviewMessage::Hide` that finishes
/// it.
///
/// ORDER: `pdf_viewer::close_all()` -> `end_pin(reason, &Win32PinWindow)` -> clear
/// `pin_stands_in_its_own_window` -> return `Hide`. `end_pin` clears the pin state (keyboard claim,
/// queued commands, bubble on the loop road) and publishes `PIN_UP=false` / `PIN_RESUMED=true`; the
/// `Hide` then runs the ordinary loop take-down (`take_the_hover_down`: window, player, media) with
/// `pinned()` already false, so `a_pin_owns_the_window_a_hide_would_take_down()` is false.
/// `reason` is the caller's because `Reason::exit` derives the road; every reason but
/// `Reason::Hung` is this loop road (the watchdog calls `end_pin` directly). The bubble is not in
/// the `Hide` take-down, so `end_pin` takes it down here. `debug_assert_eq!` pins `PinHide` to
/// `WithTheTakeDown`.
pub(super) fn end_pin_state(reason: Reason) -> PreviewMessage {
    // Close every PDF viewer, keeping the WebView2 environment warm under `webview_pdf_idle`
    // (`src/engines/pdf_viewer.rs::close_all`); a viewer behind a gone window is unreachable.
    crate::engines::pdf_viewer::close_all();

    let owed = end_pin(reason, &Win32PinWindow);

    // ORDER: clear the own-window flag AFTER `end_pin`, never before. The teardown reads it through
    // `pinned_window()` (`PinWindow::hwnd`) to release capture, return the keyboard and hide the
    // pin's own window; clearing first made it act on the hidden `PREVIEW_HWND` and left the real
    // pin window on screen holding a capture nothing released (see `pin_stands_in_its_own_window`).
    pin_stands_in_its_own_window(false);

    debug_assert_eq!(
        owed,
        PinHide::WithTheTakeDown,
        "the loop's own tick brings the window down as part of the message below"
    );

    PreviewMessage::Hide
}

/// Live `PinWindow` adapter: the only non-test implementation, acting on this app's own windows
/// from the loop thread (the other, `RecordedPinWindow`, is `#[cfg(test)]`).
///
/// Handles cross the trait as `isize` (`0` = no window; raw pointers may cross threads); each
/// method is one Win32 call on a window this app owns, or reads a handle from the slot it was
/// created into (`pinned_window`). XREF: `src/ui/preview_window/pin_window/window.rs::PinWindow`.
#[derive(Clone, Copy)]
pub(super) struct Win32PinWindow;

impl PinWindow for Win32PinWindow {
    fn hwnd(&self) -> isize {
        pinned_window().0 as isize
    }

    fn foreground(&self) -> isize {
        // SAFETY: raw `GetForegroundWindow` FFI read of a handle; no pointer is dereferenced.
        unsafe { GetForegroundWindow().0 as isize }
    }

    fn pointer(&self) -> Option<(i32, i32)> {
        cursor_screen_point()
    }

    fn window_box(&self, hwnd: isize) -> Option<ScreenRegion> {
        let (left, top, width, height) = window_origin(HWND(hwnd as *mut _))?;
        Some((left, top, left + width, top + height))
    }

    fn capture(&self, hwnd: isize) {
        // SAFETY: `SetCapture` is per-thread; the sole production caller is
        // `src/ui/preview_window/pin_drag.rs::begin_pin_drag` on the loop thread's own window
        // procedure, and `hwnd` is this app's pin or preview window. A dead handle returns NULL (no
        // capture) rather than faulting; the return is ignored.
        let _ = unsafe { SetCapture(HWND(hwnd as *mut _)) };
    }

    fn release_capture(&self, hwnd: isize) {
        // SAFETY: `release_pin_capture` releases only when `GetCapture() == hwnd`
        // (`src/ui/preview_window/pin_geometry.rs::release_pin_capture`); `hwnd` is this app's pin
        // or preview window, and a dead handle merely fails that check.
        unsafe { release_pin_capture(HWND(hwnd as *mut _)) }
    }

    fn set_focusable(&self, hwnd: isize, focusable: bool) {
        // ORDER: trace before the call: after `pin_set_focusable` the window no longer reports the
        // style it wore while focusable.
        if pin_trace::wanted() {
            note_pin_trace!(
                "set_focusable {} {}",
                pin_trace::a_window_description(HWND(hwnd as *mut _)),
                focusable as u8
            );
        }
        // SAFETY: `pin_set_focusable` only reads/writes this app's own window ex-style
        // (`GWL_EXSTYLE`); a dead handle yields `GetWindowLongPtrW == 0` and returns early
        // (`src/ui/preview_window/pin_model.rs::pin_set_focusable`).
        unsafe { pin_set_focusable(HWND(hwnd as *mut _), focusable) }
    }

    fn set_focus(&self, hwnd: isize) {
        let asked =
            pin_trace::wanted().then(|| pin_trace::a_window_description(HWND(hwnd as *mut _)));
        // SAFETY: raw `SetFocus` FFI; `hwnd` is `0` (drop this thread's focus) or a window owned by
        // the calling thread. A refusal returns NULL and is ignored; no pointer is dereferenced.
        let _ = unsafe { SetFocus(HWND(hwnd as *mut _)) };
        if let Some(asked) = asked {
            // Trace the answer (`GetFocus()`), not the ask: `pin_window::take_keyboard` records the
            // claim only on the answer (`pin_is_focused()`).
            note_pin_trace!(
                "set_focus {asked} -> focus={}",
                pin_trace::a_window_description(unsafe { GetFocus() })
            );
        }
    }

    fn set_foreground(&self, hwnd: isize) {
        let asked =
            pin_trace::wanted().then(|| pin_trace::a_window_description(HWND(hwnd as *mut _)));
        // SAFETY: raw `SetForegroundWindow` FFI; `hwnd` is this app's pin window or a foreground
        // window recorded earlier (possibly dead since). No handle is dereferenced; a dead or
        // refused handle returns FALSE and disturbs nothing.
        let _ = unsafe { SetForegroundWindow(HWND(hwnd as *mut _)) };
        if let Some(asked) = asked {
            // Trace after the ask: a grant raises the named window, so the pin's z-order is read
            // afterwards (a hand-back to a window behind the pin leaves the pin under it).
            let pin = self.hwnd();
            note_pin_trace!(
                "set_foreground {asked} asked -> foreground={} pin above={}",
                pin_trace::a_window_description(unsafe { GetForegroundWindow() }),
                pin_trace::what_is_above(HWND(pin as *mut _))
            );
        }
    }

    fn hide_pin_windows(&self) {
        // SAFETY: `hide_pinned_windows` hides this app's own preview/real pin windows, popups and
        // band siblings (player, film host, browser page); `hide_pin_taskbar` hides the stand-in.
        // All take handles from this app's own slots and Win32 ignores dead ones.
        // `hide_minimized_pin` then hides the bubble and, when `!a_button_is_owed()`, the stand-in.
        unsafe {
            hide_pinned_windows();
            hide_pin_taskbar();
        }
        hide_minimized_pin();

        // A gone pin holds no button still, and the real pin window is kept between pins: a forced
        // still left on it freezes the next pin's hover to the last pin's picture. XREF:
        // `src/ui/preview_window/pin_taskbar.rs::the_buttons_still_is_the_apps_own`,
        // `src/ui/preview_window/pin_taskbar_mirror.rs::forget_the_pin_picture`.
        if let Some(pin) = pin_real_window::real_pin_window() {
            // SAFETY: `pin` is this app's own real pin window; DWM attribute write, no deref.
            unsafe { pin_taskbar::the_buttons_still_is_the_apps_own(pin, false) };
        }
        pin_taskbar_mirror::forget_the_pin_picture();
    }

    fn hide_pin_bubble(&self) {
        // Hide the bubble and, when `!a_button_is_owed()`, the taskbar stand-in (`hide_minimized_pin`).
        // Then destroy the stand-in: `hide_pin_taskbar` stops the DWM mirror
        // (`pin_taskbar_mirror::stop_pin_mirror`) and only hides the window
        // (`ShowWindow(SW_HIDE)`), leaving a hidden window with its Shell taskbar
        // registration/button alive for a pin that is ending. `close_pin_taskbar` destroys it,
        // stops the mirror and forgets the picture/toolbar; the next pin creates a fresh one
        // (`pin_taskbar::pin_taskbar_window`).
        hide_minimized_pin();
        // SAFETY: `close_pin_taskbar` destroys this app's own taskbar stand-in window
        // (`PIN_TASKBAR_HWND`) on its owner thread (the loop).
        unsafe { close_pin_taskbar() };
    }

    fn show_pin_bubble(&self, anchor: ScreenRegion) {
        // SAFETY: creates/shows this app's own rounded bubble window at `anchor`; no caller handle.
        unsafe { show_pin_bubble(anchor) };
    }

    fn destroy_pin_bubble(&self) {
        let _ = destroy_pin_bubble();
    }

    fn install_pin_surface(&self, _box_: ScreenRegion) {
        let hwnd = HWND(self.hwnd() as *mut _);
        if !hwnd.is_invalid() {
            // SAFETY: shows/paints this app's own pin window; null guarded by `is_invalid`.
            unsafe { show_pinned_window(hwnd) };
        }
    }

    fn repaint(&self) {
        // SAFETY: `render_layered_preview` re-reads `pinned_window()` when pinned (else uses `hwnd`)
        // and returns if `GetWindowRect` fails; both are this app's own windows and the layered blit
        // only reads a surface this app painted (`src/ui/preview_window/paint.rs`).
        let hwnd = HWND(self.hwnd() as *mut _);
        if !hwnd.is_invalid() {
            unsafe { render_layered_preview(hwnd) };
        }
    }

    fn post(&self, hwnd: isize, message: u32) {
        // SAFETY: raw `PostMessageW` FFI; `hwnd` may be 0 or dead (returns FALSE, ignored). Caller:
        // `end_pin`'s watchdog arm posts `WM_PIN_RELEASE_POINTER` to the pin/preview handle recorded
        // before teardown (`src/ui/preview_window/pin_window.rs::end_pin`).
        let _ = unsafe { PostMessageW(HWND(hwnd as *mut _), message, WPARAM(0), LPARAM(0)) };
    }
}

/// The rest of a pin's end that lies outside the pin state.
///
/// ORDER/CONTRACT: called by `pin_window::end_pin` after `PIN_STATE.end` and `publish_pin_up(false)`
/// on BOTH exit roads (loop tick and watchdog thread), so `pinned()` is already false here and
/// window calls must not assume the owner thread (e.g. `destroy_pin_menu_window` only hides on the
/// watchdog thread). Clears, in order: planner job slot `PIN_JOBS.0`; bubble latches
/// `PIN_BUBBLE_MOVED`/`PIN_BUBBLE_CARRIED`/`PIN_BUBBLE_DRAG`; `PIN_BOX_REQUEST`;
/// `hold_the_picture_on_its_frame(false)`; `pin_scrub::forget` + `pin_index::forget`;
/// `pin_navigation::clear_folders`; `pin_playlist::clear_playlist`; `bubble_stream::settle(false,
/// None)`; `flush_deferred_preview_hide`; `pin_film_host::take_down_the_pin_film_host`;
/// `destroy_pin_menu_window`; pending pinned relaunch kill/hand-off;
/// `settle_the_retirement_for_a_pin_that_is_going`;
/// `pin_film_host::settle_the_handover_for_a_pin_that_is_going`.
/// WHY a separate function: these belong to other owners (the planner holds `PIN_JOBS.0` across a
/// `Condvar::wait_timeout`; windows, caches and process records are theirs) and it runs with no
/// `PIN_STATE` lock held, so one exit list covers every road out of a pin without nesting the pin
/// lock inside another owner's.
pub(super) fn end_pin_beside_the_state() {
    // Drop a queued walk job from the planner slot (`src/ui/preview_window/pin_walk.rs::PIN_JOBS`):
    // a queued walk for a pin that is gone is not worth starting.
    if let Ok(mut jobs) = PIN_JOBS.0.lock() {
        *jobs = None;
    }

    // Clear the bubble drag latches: `PIN_BUBBLE_DRAG` (active drag slot; left set, the next bubble
    // reads a press as the end of a drag begun before it existed), `PIN_BUBBLE_MOVED` (slop passed)
    // and `PIN_BUBBLE_CARRIED` (dragged since show; `restore_pin` must not read a stale carried
    // latch). XREF `src/ui/preview_window/pin_bubble.rs`.
    PIN_BUBBLE_MOVED.store(false, Ordering::Release);
    PIN_BUBBLE_CARRIED.store(false, Ordering::Release);
    if let Ok(mut drag) = PIN_BUBBLE_DRAG.lock() {
        *drag = None;
    }

    // Drop a pending box request (`PIN_BOX_REQUEST`, written by `pin_drag::finish_pin_drag` for the
    // loop's next tick): it belongs to the dragging pin, and replaying it would lay the next pin
    // out at a box dragged for a window that is gone (`pin_bubble.rs::PIN_BOX_REQUEST`).
    if let Ok(mut request) = PIN_BOX_REQUEST.lock() {
        *request = None;
    }

    // Release a held picture frame: a pin taken down mid-drag/seek never reaches its own release,
    // and `PICTURE_HELD_ON_ITS_FRAME` is a static, not a pin field — left set, the next pin's
    // animation stays frozen on the last hand's frame
    // (`src/ui/preview_window/pin_playback.rs::hold_the_picture_on_its_frame`).
    hold_the_picture_on_its_frame(false);

    // Drop decoded frame runs held for the pin: `pin_scrub::forget` (scrub run) and
    // `pin_index::forget` (decoded GIF index; also bumps `INDEX_WALK` to cancel an in-flight walk).
    // A long animation is the largest allocation this app holds; it belongs to the pin, not the
    // process.
    pin_scrub::forget();
    pin_index::forget();

    // Drop folder scans cached for the walk
    // (`src/ui/preview_window/pin_navigation.rs::clear_folders`): the pin's folder session, not the
    // process's; a gone pin keeps no listing of a folder it was stepping through.
    pin_navigation::clear_folders();

    // Drop the sound card's playlist band rows/state
    // (`src/ui/preview_window/pin_playlist.rs::clear_playlist`): the pin's own list.
    pin_playlist::clear_playlist();

    // Stop the bubble's side-read film decode (`src/ui/preview_window/bubble_stream.rs::settle`):
    // normally reconciled by the loop tick while collapsed (`src/ui/preview_window/event_loop.rs`),
    // which a pin closed straight from the bubble never reaches again. `settle(false, None)` ends
    // a live child and drops a held/refused stream; no-op when none.
    bubble_stream::settle(false, None);

    // Flush a pending deferred hover-preview hide now (`flush_deferred_preview_hide`, the 1-frame
    // handoff delay): unpin must never leave `PREVIEW_HWND` up behind the gone pin.
    flush_deferred_preview_hide();

    // Take down the pinned film host (top-level window of this app's that owns the pin's chrome and
    // holds the DWM thumbnail of the hosted player) and its hosted player: a host left behind a gone
    // pin is a black band in the next pin's picture
    // (`src/ui/preview_window/pin_film_host.rs::take_down_the_pin_film_host`). Terminates the hosted
    // pid; drops its `engine_processes` record only when already dead.
    // SAFETY: touches only this app's own host window and its child player process.
    unsafe {
        pin_film_host::take_down_the_pin_film_host();
    }

    // Destroy the card's menu popup
    // (`src/ui/preview_window/pin_menu_window.rs::destroy_pin_menu_window`): it stands for the pin,
    // clears `PIN_MENU_HWND` and its layered surface; the next menu makes a new one. GOTCHA: on the
    // watchdog thread `DestroyWindow` is refused and it only hides.
    // SAFETY: this app's own menu window handle (`PIN_MENU_HWND`); destroy-or-hide is thread-safe.
    unsafe {
        destroy_pin_menu_window();
    }

    // Kill an in-flight pinned relaunch (`pending_pinned_relaunch`): a pin ended behind that
    // relaunch's cover leaves a player nothing will show. `reap_superseded_relaunch` kills it and
    // forgets the record only on a confirmed death (a source already standing as the picture is
    // left alone and just forgotten). If the record is still pending (kill unconfirmed), hand its
    // pid to the orphan reaper (`video_retire::retire_orphaned_player`, retried every tick by
    // `settle_orphaned_video_kills`) because the pin is going away and no settle would retry it,
    // then clear the pending record. Never blocks waiting for the death.
    if pending_pinned_relaunch().is_some() {
        let _ = reap_superseded_relaunch();
        if let Some(still) = pending_pinned_relaunch() {
            retire_orphaned_player(still.pid);
            clear_pending_pinned_relaunch();
        }
    }

    // End a player a walk step parked behind the picture it was replacing: the pin's end leaves no
    // picture to hand it over to, so end it now instead of leaving it to the loop tick settle
    // (`src/ui/preview_window/video_retire.rs::settle_the_retirement_for_a_pin_that_is_going`); an
    // unconfirmed kill goes to the orphan reaper there. Without this the old player stayed running,
    // its window standing over the listing the next hover is made in.
    settle_the_retirement_for_a_pin_that_is_going();

    // Disarm a pinned-film handover wait and retire the hover it froze
    // (`src/ui/preview_window/pin_film_host.rs::settle_the_handover_for_a_pin_that_is_going`): a pin
    // closed while its hosted player is still opening has no picture to hand over.
    // SAFETY: acts only on this app's own film host state and the frozen hover it holds.
    unsafe {
        pin_film_host::settle_the_handover_for_a_pin_that_is_going();
    }
}

/// Whether the thing a pin is a window onto is still there; false ends the pin with
/// `Reason::MediaGone` (`src/ui/preview_window/pin_geometry.rs::pin_command_request`).
///
/// CONTRACT (checked in order):
/// - `navigating` -> `true` (advance in flight, `a_file_is_on_its_way` in `event_loop.rs`).
/// - `CURRENT_MEDIA` lock poisoned -> `true`; media slot `None` -> `false` (already come apart).
/// - `pin_bubble_pause().is_some()` -> `true` (playback parked by the collapsed bubble, restored
///   later; `BubblePause` in `src/ui/preview_window/pin_model.rs`).
/// - `pin_is_collapsed()` -> `true` (bubble/taskbar stand-in shows an app-held picture, not player).
/// - `Video`: `a_relaunch_is_in_flight()` -> `true`, else `is_video_process_running()`.
/// - `Audio`: `true` (card text is app-drawn; player between passes; `wrap_audio_player`).
/// - `NativeVideo`: `video_player::is_playing()` (session exists and not failed).
/// - `EngineSvg | EngineFont`: `webview_preview::is_behind(&path)` for the pin's path
///   (`src/engines/webview_preview/api.rs`; true while the browser is still starting via `owed`).
/// - `Unplayable` (explicit) and all remaining kinds (`_`): `true`.
///
/// WHY `navigating`: a swap empties `CURRENT_MEDIA` before it knows whether the incoming file
/// plays (`swap_pinned_media`), so a refused swap leaves the slot empty; read as "came apart" that
/// closed the window a tick before the walk could step on. A refused picture never empties it
/// (`pin_step_off`).
pub(super) fn pin_media_is_alive(navigating: bool) -> bool {
    // Advance in flight: the incoming file answers for the pin, not the player behind the old one.
    if navigating {
        return true;
    }

    // INVARIANT: copy `media_type` and drop the `CURRENT_MEDIA` guard before asking any predicate.
    // `is_video_process_running` re-locks `CURRENT_MEDIA`; holding the non-reentrant mutex across
    // it deadlocks this thread and the loop never draws another frame. Poisoned lock -> `true`.
    let kind = {
        let Ok(media) = CURRENT_MEDIA.lock() else {
            return true;
        };
        let Some(media) = media.as_ref() else {
            // No media behind the pin: already come apart -> `false`.
            return false;
        };

        media.media_type
    };

    // Parked playback (`BubblePause`) is not something that came apart: a player this app ended or
    // an engine it paused; restore puts it back. Checked before the per-kind arms below, one of
    // which would answer "gone" for a player deliberately not running.
    if pin_bubble_pause().is_some() {
        return true;
    }

    // GOTCHA: a collapsed pin (bubble or taskbar stand-in) always answers `true`. The bubble shows
    // an app-held picture (a `bubble_stream` frame, an engine frame, the collapse still), not the
    // player's window; without this a walk step whose player never came up was read as the pin
    // coming apart and closed a bubble over a press that only asked for the next file (`PinStep`,
    // `pin_swap::abandon_pin_swap`). After `restore_pin` (collapsed false) the same gone player
    // fails the kind arm and ends the pin. A taskbar stand-in can outlive its film instead.
    if pin_is_collapsed() {
        return true;
    }

    match kind {
        MediaType::Video => {
            // A relaunch in flight keeps the pin alive: the previous player still draws until the
            // new one takes over (`pin_playback::relaunch_pinned_player`); a gone player with its
            // replacement on the way is not a pin that came apart.
            if a_relaunch_is_in_flight() {
                return true;
            }
            is_video_process_running()
        }
        // A sound card is app-drawn text; its player is between passes, not gone.
        MediaType::Audio => true,
        MediaType::NativeVideo => video_player::is_playing(),
        // Engine-drawn document/page/specimen: `webview_preview::is_behind` answers from the engine
        // standing behind the pin's path (host HWND or `owed(path)`), not from a pixel window — a
        // starting browser has no window yet. `pinned_media_owner` takes the pin lock after the
        // media lock is dropped, never across it.
        MediaType::EngineSvg | MediaType::EngineFont => {
            pinned_media_owner().is_some_and(|(path, _)| webview_preview::is_behind(&path))
        }
        // `Unplayable` (the failure cross, `pin_walk::show_pin_failure`) is an app-held frame:
        // written out, not left to `_`, so the catch-all cannot silently change it.
        MediaType::Unplayable => true,
        // Remaining kinds (app-held frames, text/PDF pages, `Loading`, `Model`) -> `true`.
        _ => true,
    }
}

/// How long a player started for a pinned `MediaType::Video` file may take to draw before it is
/// read as a refusal (failed file) rather than a pin that came apart.
/// UNIT: 3 s (`Duration`), well under `VIDEO_START_WAIT_SECS` (10 s,
/// `src/ui/preview_window/video_playback.rs`): that bounds a start while a window is coming up;
/// here the player is already gone. FFmpeg's player exits on an unreadable file well inside a
/// second, so 3 s is generous for the refusal to arrive. Past the give-up a gone player is a film
/// watched to its end or a window the user closed, not a failed file.
/// XREF: `pin_media_failed_before_a_frame`; test
/// `src/ui/preview_window/tests/pin_player_failure.rs`.
pub(super) const PIN_PLAYER_GIVE_UP: Duration = Duration::from_secs(3);

/// The pinned file whose player died before drawing anything of it, if the media on screen now is
/// such a file: `Some(path)` lets the loop treat it as a refusal (`retry_video_only` -> rebuild
/// picture-only, else `pin_step_off` + `show_pin_failure` when the walk is exhausted).
///
/// CONTRACT per kind (kind copied out before any predicate re-locks `CURRENT_MEDIA`):
/// - `NativeVideo`: `video_player::failing_before_a_frame()` or `a_video_only_retry_failed()`,
///   filtered to `pinned_path()`. `failing_before_a_frame` excludes a file that played then died.
/// - `Video` (FFmpeg/ffplay): relaunch in flight -> `None`; still running -> `None`; else
///   `Some(pinned_path())` only while `player_started.elapsed() < PIN_PLAYER_GIVE_UP`.
/// - any other kind / poisoned lock / no media -> `None`.
///
/// `player_started` is when the current on-screen player was started (loop local
/// `pin_player_started` in `event_loop.rs`), passed in because a dead player cannot report it.
/// Other side of `pin_media_is_alive`: that asks whether the source is still there, this whether
/// it ever arrived. XREF: callers `event_loop.rs` tick;
/// tests `src/ui/preview_window/tests/pin_player_failure.rs`.
pub(super) fn pin_media_failed_before_a_frame(player_started: Option<Instant>) -> Option<PathBuf> {
    // Copy `media_type` and drop the `CURRENT_MEDIA` guard at the end of this statement, before
    // asking anything about it (`is_video_process_running` re-locks it; see `pin_media_is_alive`).
    let kind = CURRENT_MEDIA
        .lock()
        .ok()?
        .as_ref()
        .map(|media| media.media_type)?;

    match kind {
        // Engine failure for the pinned file only: the pin shows `pinned_path()`, not whatever
        // session the engine may be running.
        MediaType::NativeVideo => video_player::failing_before_a_frame()
            .or_else(video_player::a_video_only_retry_failed)
            .filter(|path| pinned_path().as_deref() == Some(path.as_path())),
        MediaType::Video => {
            // A player killed for a relaunch is not a failed file: its replacement is on its way
            // (same in-flight fact as `pin_media_is_alive`); otherwise a tick inside the give-up
            // window would show the failure mark before the replacement lands.
            if a_relaunch_is_in_flight() {
                return None;
            }

            if is_video_process_running() {
                return None;
            }

            // Refusal window only: a gone player at or past `PIN_PLAYER_GIVE_UP` is a film watched
            // to its end or a closed window, not a failed file.
            player_started
                .filter(|started| started.elapsed() < PIN_PLAYER_GIVE_UP)
                .and_then(|_| pinned_path())
        }
        // Every other kind is app-drawn or has its own wait for being up; a refused file's player
        // is not how those come apart.
        _ => None,
    }
}

/// Loop-owned snapshot handed into a pinned sound card's relayout/repaint (`audio_card`,
/// `MediaData::relayout_audio_card`): player clock, held second, marquee offsets, dpi and chrome.
/// Built from the loop's own locals (`src/ui/preview_window/event_loop.rs`); not stored on media.
#[derive(Clone, Copy)]
pub(super) struct AudioCardClock {
    pub(super) started: Option<Instant>,
    pub(super) from: f64,
    /// Held second (`Some` = held; UNIT: seconds into the file), returned directly by `audio_clock`.
    /// FFmpeg route: the app ended the player and restarts from this second; native route pauses
    /// in place (`paused` stays `None`, `video_player::is_paused` answers). `Some(0.0)` marks a held
    /// pass end (`src/ui/preview_window/pin_playback.rs::toggle_pinned_audio`).
    pub(super) paused: Option<f64>,
    pub(super) name_offset: i32,
    /// Marquee scroll of the card's second (facts) line. UNIT: px; `Card::facts_offset`, non-zero
    /// only while the line overflows its box (`src/text/audio_preview/card.rs::Card::facts_offset`).
    pub(super) facts_offset: i32,
    pub(super) dpi: u32,
    /// Pin card controls snapshot from `pinned_audio_chrome`, taken BEFORE the media lock: card
    /// relayout/repaint run with `CURRENT_MEDIA` held, and taking the pin lock under it inverts the
    /// pin -> media lock order (`src/text/audio_preview/card.rs::Card::controls`).
    pub(super) chrome: Option<CardChrome>,
}

/// Standing pin's `(path, dpi)`, cloned out from under `PIN_STATE` so callers never hold the pin
/// lock across layout/decode. `None` when no pin is up.
pub(super) fn pinned_media_owner() -> Option<(PathBuf, u32)> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    Some((pin.path.clone(), pin.dpi))
}

/// Full pixel height (`UNIT: physical px`) of the display the standing pin is on
/// (`PinnedPreview::screen_height`); `None` when no pin. Text/archive font size is a share of it
/// (`src/text/text_paint.rs::TextMetrics::for_screen_height`); callers fall back to
/// `TEXT_FONT_REFERENCE_HEIGHT` (`pin_install.rs`) or the hover's drawn screen height
/// (`pointer.rs`).
pub(super) fn pinned_screen_height() -> Option<u32> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    Some(pin.screen_height)
}

/// Standing pin window box: `(window_box, width, height)` with width/height clamped `.max(1)`, or
/// `None` with no pin (`PinnedPreview::window_box` includes the sound-card playlist band).
pub(super) fn pinned_window_box() -> Option<(ScreenRegion, i32, i32)> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    let window = pin.window_box();
    Some((
        window,
        (window.2 - window.0).max(1),
        (window.3 - window.1).max(1),
    ))
}

/// The standing pin's window handle for loop-side roads with no message `hwnd` in hand.
///
/// CONTRACT: `pin_is_its_own_window() && real_pin_window()` -> the pin's own top-level HWND; else
/// `PREVIEW_HWND`. Same source `Win32PinWindow::hwnd` reads and what `render_layered_preview`,
/// `raise_pinned_preview` / `raise_pinned_window` are given. Callers include box changes, file
/// steps and teardown (loop work that has no window-procedure message in hand).
pub(super) fn pinned_window() -> HWND {
    if pin_is_its_own_window() {
        if let Some(hwnd) = pin_real_window::real_pin_window() {
            return hwnd;
        }
    }

    HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _)
}

/// Whether a pin's window is down: `!IsWindowVisible(hwnd) || IsIconic(hwnd)` (hidden, or
/// minimized as the Shell leaves it under the desktop).
///
/// CONTRACT: pass the pin's own window (`pinned_window()`). An own-window pin hides `PREVIEW_HWND`,
/// so asking the preview window answers "down" for the pin's whole life and a tick restore would
/// re-show it every tick. Callers: `the_pin_owes_a_show` (preview-window branch),
/// `show_pinned_window` (`on_the_screen`), restore roads, `pin_bubble` still capture.
/// WHY the caller matters: a restore reading the wrong handle moved the pin to the box its state
/// held (`real_pin_window_at`) instead of using its own paint path, stretching each zoom-travel
/// frame into the next box (`render_layered_preview`, `step_pin_zoom`).
pub(super) fn the_pin_window_is_down(hwnd: HWND) -> bool {
    !unsafe { IsWindowVisible(hwnd) }.as_bool() || unsafe { IsIconic(hwnd) }.as_bool()
}

/// Whether a window restore just brought a collapsed own-window pin back: queues
/// `PinCommand::CameBack` and returns `true`.
///
/// CONTRACT: `true` iff `msg == WM_SIZE && wparam == SIZE_RESTORED && pin_is_collapsed() &&
/// pin_is_its_own_window() && !the_pin_is_being_put_down() && IsWindowVisible(hwnd)`. Callers:
/// `src/ui/preview_window/window_proc.rs` (`WM_SIZE` of the pin's own window) and
/// `src/ui/preview_window/pin_film_host.rs` (the host owning the pin's chrome and the Shell's
/// taskbar button on that road); shared so the two roads cannot drift. The command handler
/// (`pin_geometry.rs`) restores the pin via `restore_pin(.., PinRestore::TheShell)` (state +
/// parked playback, no focus steal).
///
/// WHY `WM_SIZE`/`SIZE_RESTORED`, not `WM_SYSCOMMAND`: every restore road leaves `SIZE_RESTORED`
/// (Shell taskbar button, `ShowWindow`, `Win`+`D`); some never send `WM_SYSCOMMAND`.
/// WHY `IsWindowVisible` only, not `!IsIconic`: a Shell restore delivers messages one at a time and
/// `IsIconic` is still true on the restore message; gating on `!IsIconic` refused the restore and
/// left the pin on screen while state still thought it was away (black band, dead seek/menu).
/// WHY `the_pin_is_being_put_down`: minimizing a hidden window shows it first, which can emit
/// `SIZE_RESTORED` on the way down (`ASKING_THE_PIN_DOWN` in `pin_bubble.rs::ask_the_pin_down`).
/// WHY `pin_is_its_own_window` + `IsWindowVisible`: only a taskbar-collapsed own-window pin is
/// minimized (still visible) and gets a `WM_SIZE` restore; a bubble-collapsed pin hides its window.
pub(super) fn the_pin_came_back(hwnd: HWND, msg: u32, wparam: WPARAM) -> bool {
    if msg != WM_SIZE
        || wparam.0 as u32 != SIZE_RESTORED
        || !pin_is_collapsed()
        || !pin_is_its_own_window()
        || the_pin_is_being_put_down()
        || !unsafe { IsWindowVisible(hwnd) }.as_bool()
    {
        return false;
    }

    ask_pin(PinCommand::CameBack);
    true
}

/// Whether the standing pin is still stood in by its loading frame: `CURRENT_MEDIA`'s media has
/// `loading_start.is_some()`.
///
/// CONTRACT: `loading_start` is stamped by `create_loading_media`/`create_loading_media_of_kind`
/// (`src/ui/preview_window/loading_paint.rs`), the animated streaming loaders
/// (`load_animated_gif`/`_apng`/`_webp`, `animated.rs`) and `show_failure_mark` (hover mark);
/// ordinary loaded media leaves it `None`. No media or poisoned lock -> `false`.
/// Caller: `the_pin_owes_a_show` (holds a loading-frame pin down until its frame lands).
fn pin_awaits_its_first_frame() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().and_then(|media| media.loading_start))
        .is_some()
}

/// Whether the tick's restore puts the pin's window back on the screen: pin up and not collapsed,
/// foreground not the desktop, then the branch-specific away test below.
///
/// CONTRACT: `false` when `!pinned()`, `pin_is_collapsed()`, `foreground_is_the_desktop(foreground)`,
/// `pin_film_host::pin_handover_armed()`, `pin_awaits_its_first_frame()`, or
/// `pin_film_host::the_pins_chrome_is_owned()`. Else own-window pin (`pin_is_its_own_window()`):
/// `!IsWindowVisible(hwnd)` (hidden only — a Shell-minimized window is still visible and is left to
/// its taskbar button); preview-window pin: `the_pin_window_is_down(hwnd)` (`!IsWindowVisible ||
/// IsIconic`, covering a `Win`+`D` minimize of the preview window). Caller: the preview loop tick
/// (`src/ui/preview_window/event_loop.rs`), which then calls `show_pinned_window`.
///
/// WHY visibility only for an own-window pin: Windows keeps that window — its taskbar button, `Show
/// Desktop` and the Shell restore it, and a press on it is the Shell's to answer. A tick that raised
/// an iconic own-window pin would make its button able to restore and never minimize. The hidden
/// case is a safety net for the Shell taking the window off screen rather than minimizing it;
/// nothing of this app hides the pin's own window while the pin is up (a collapse is refused above
/// by `pin_is_collapsed()`).
pub(super) fn the_pin_owes_a_show(hwnd: HWND, foreground: HWND) -> bool {
    if !pinned() || pin_is_collapsed() || unsafe { foreground_is_the_desktop(foreground) } {
        return false;
    }

    // Handover-armed pin: held down until its first hosted film frame; the handover shows it
    // (`pin_film_host::settle_pin_handover`).
    if pin_film_host::pin_handover_armed() {
        return false;
    }

    // Loading-frame pin: still stood in by the stand-in (`pin_awaits_its_first_frame`, set by
    // `pin_install.rs::take_up_a_cold_pin`). Taken away while loading, it stays down until the
    // frame lands (`loading_start` cleared); the tick's restore then answers true and shows it.
    if pin_awaits_its_first_frame() {
        return false;
    }

    // Chrome-owned pin (`pin_film_host::the_pins_chrome_is_owned`: film/model host owns the chrome):
    // Windows hides/shows an owned window with its owner, so a minimized host is what took the pin
    // down and the host's taskbar button brings the pair back; restoring the chrome here would
    // stand it over the minimized host, film behind it, with no button of its own
    // (`pin_film_host::own_the_pin_window`).
    if pin_film_host::the_pins_chrome_is_owned() {
        return false;
    }

    if pin_is_its_own_window() {
        return !unsafe { IsWindowVisible(hwnd) }.as_bool();
    }

    the_pin_window_is_down(hwnd)
}

/// Whether the pin taken up on a file stands in the pin's own top-level window; decided once at
/// the take-up and written via [`pin_stands_in_its_own_window`].
///
/// CONTRACT: `Some(MediaType::Video)` -> `matches!(video_route(path), VideoRoute::Mpv |
/// VideoRoute::Ffplay)` (the live route: mpv and FFmpeg's player films both stand in the pin's own
/// window; a `MediaEngine` film is `MediaType::NativeVideo`, handled below). Every other concrete
/// kind — including `EngineSvg` and `EngineFont`, whose WebView2 page is a top-level window of
/// this app placed in the pin's band (`place_pinned_siblings`, `Host::put_window`: a running page
/// in front of the pin, a drawn page as an invisible click-through source sampled through the
/// Shell thumbnail) — returns `true`; the pin's own window is the one Windows activates, lists
/// and gives a taskbar button to. Placeholder kinds (`Loading`, `Unplayable`) and `None` ask the
/// file's route instead (`a_pin_of_this_file_stands_in_its_own_window`).
///
/// XREF: `MediaType::draws_in_a_window_of_its_own` is the separate question of whether the band's
/// picture is another window's (asked by `pin_taskbar_mirror::mirror_source`).
/// Tests: `src/ui/preview_window/tests/pin_window_kind.rs`.
///
/// ORDER: `pin_is_its_own_window` is written from this answer, so nothing asked here may read it.
pub(super) fn pin_should_stand_in_its_own_window(kind: Option<MediaType>, path: &Path) -> bool {
    match kind {
        // ORDER: `pin_is_its_own_window` is written from this answer (`pin_stands_in_its_own_window`),
        // so the film-host road (`pin_film_host::the_film_is_shown_in_a_host`, which requires it)
        // cannot be asked here. `video_route` is live: Mpv/Ffplay -> own-window pin; MediaEngine
        // films are `MediaType::NativeVideo` and fall to the arm below.
        Some(MediaType::Video) => matches!(video_route(path), VideoRoute::Mpv | VideoRoute::Ffplay),
        Some(kind) if !matches!(kind, MediaType::Loading | MediaType::Unplayable) => {
            // Every other concrete kind is the pin's own window — including the browser's
            // `EngineSvg` (SVG document, engine-drawn HTML) and `EngineFont` (specimen): the page
            // is a window placed in the pin's band and the pin's window is the frame around it
            // (`Host::put_window`, `place_pinned_siblings`).
            true
        }
        _ => a_pin_of_this_file_stands_in_its_own_window(path),
    }
}

/// Whether a file whose media is a placeholder (`Loading`, `Unplayable`) or absent (`None`) belongs
/// in the pin's own window: asks the file's route (`HoverFacts::read(path).route.drawn_by`).
///
/// CONTRACT: `DrawnBy::MediaEngine` -> `video_route` is one of `MediaEngine | Mpv | Ffplay`
/// (`NoPreview` -> `false`; mpv, FFmpeg's player and the media engine all stand in the pin's own
/// window, the media engine drawing into this app's own surface). Every other `DrawnBy`
/// (`WebView` SVG/HTML/specimen, `Native`, `Card`, `Nothing`) -> `true`: a reader or card of this
/// app's, or a browser page placed in the band the pin's own window frames (see
/// `place_pinned_siblings`, `MediaType::draws_in_a_window_of_its_own`).
fn a_pin_of_this_file_stands_in_its_own_window(path: &Path) -> bool {
    use crate::formats::routing::DrawnBy;

    match HoverFacts::read(path).route.drawn_by {
        DrawnBy::MediaEngine => matches!(
            video_route(path),
            VideoRoute::MediaEngine | VideoRoute::Mpv | VideoRoute::Ffplay
        ),
        DrawnBy::WebView(_) | DrawnBy::Native(_) | DrawnBy::Card | DrawnBy::Nothing => true,
    }
}

/// Whether the standing pin has its own top-level window: `pinned() && PIN_IS_ITS_OWN_WINDOW`.
///
/// That window is what Windows activates on a press, lists in Alt+Tab and gives a taskbar button
/// to; the preview's window is a tool window that never takes focus. The answer is stored at the
/// take-up (`pin_stands_in_its_own_window`), not re-asked of the media per road.
pub(super) fn pin_is_its_own_window() -> bool {
    pinned() && PIN_IS_ITS_OWN_WINDOW.load(Ordering::SeqCst)
}

/// Write whether the pin that is up stands in its own window.
/// CONTRACT: written at the take-up from `pin_should_stand_in_its_own_window` and cleared in
/// `end_pin_state` after the teardown (the teardown itself asks `pinned_window()`).
pub(super) fn pin_stands_in_its_own_window(its_own: bool) {
    PIN_IS_ITS_OWN_WINDOW.store(its_own, Ordering::SeqCst);
}

/// Whether the pin that is up stands in its own window; written at take-up from the kind, or from
/// the file's route for a placeholder (`pin_should_stand_in_its_own_window`), read via
/// `pin_is_its_own_window`.
static PIN_IS_ITS_OWN_WINDOW: AtomicBool = AtomicBool::new(false);

/// Put a pinned window up at the box its state says, painted before shown; returns early while
/// collapsed, while `the_pins_page_is_on_the_screen()` is false (engine page not yet presented),
/// or while `pinned_window_box()` is `None`.
///
/// WHY paint before show: between paints a layered window shows its existing surface stretched
/// into whatever box the window has (`src/ui/preview_window/paint.rs::render_layered_preview_at`).
/// A collapsed pin (bubble or taskbar stand-in) has no window to put up: its file is installed
/// behind the collapse, and `restore_pin` takes the collapse down and shows the window on it.
pub(super) unsafe fn show_pinned_window(hwnd: HWND) {
    if pin_is_collapsed() {
        return;
    }

    // Engine-page gate: the Shell thumbnails the page window, and a WebView2 source that has
    // presented nothing is drawn as its window icon (the default application pictogram). Opens
    // only once `webview_preview::showing_path()` matches the pinned file; the loop's engine-page
    // reveal block is what raises the pin then (`src/ui/preview_window/event_loop.rs`,
    // `hover_session::note_pin_page_shown`). Non-engine pins pass (`the_pins_page_is_on_the_screen`).
    if !the_pins_page_is_on_the_screen() {
        note_pin_trace!(
            "pin window: waiting for the page of {}",
            pinned_path()
                .as_deref()
                .map(pin_trace::path_name)
                .unwrap_or_else(|| "-".to_string())
        );
        return;
    }

    let Some((window, width, height)) = pinned_window_box() else {
        return;
    };

    let started = Instant::now();
    let mut created_now = false;

    // ORDER: own-window pin -> `real_pin_window_at(window)` (create/reuse the pin's own window;
    // `created_now` when this take-up made it; `None` -> return). Preview-window pin ->
    // `hide_real_pin_window()` and the caller's `hwnd`. The parameter is ignored for an own-window
    // pin: that handle comes from the state (`pinned_window`). The preview's window is NOT hidden
    // here: it stays as the placeholder until the pin window is painted and shown, then goes below
    // at the end of this function.
    //
    // WHY defer: hiding the preview first leaves the row behind showing through for the paint
    // (scale + fresh surface + compositor round trip, 1-4 frames) — the blink of a hover becoming
    // a pin.
    let hwnd = if pin_is_its_own_window() {
        created_now = pin_real_window::real_pin_window().is_none();
        let Some(hwnd) = pin_real_window::real_pin_window_at(window) else {
            return;
        };

        // Taskbar button name = the pinned file's own (`pin_taskbar::set_pin_taskbar_title`).
        pin_taskbar::set_pin_taskbar_title(hwnd);
        hwnd
    } else {
        pin_real_window::hide_real_pin_window();
        hwnd
    };

    // ORDER: read before the show below. `true` = already up (visible and not iconic); a minimized
    // window counts as down (`the_pin_window_is_down`), so it is treated as being brought back
    // rather than already standing where the user left it.
    let on_the_screen = !the_pin_window_is_down(hwnd);
    // GOTCHA: an iconic window ignores `MoveWindow`/`SetWindowPos` (measured: the rect stays the
    // minimized one and the window keeps the box it went down in), and `ShowWindow` restores it at
    // the box it went down in, not at the take-up's new box. So `iconic` is read here and the box
    // is re-applied after the show (`if iconic && !IsZoomed` below); without it a pin brought back
    // on a new file left its document placed at the new box while the window stood at the old one.
    let iconic = unsafe { IsIconic(hwnd) }.as_bool();
    if !on_the_screen {
        let _ = MoveWindow(hwnd, window.0, window.1, width, height, false);
    }

    // ORDER: film host decided before render/show. Own-window pin: a hover film whose player is
    // already in the app's host is adopted/promoted (same player, source, registration and
    // playhead — no freeze, no `time-pos` read-back, no second decode;
    // `hover_film_host::the_hover_film_to_adopt`, `pin_playback::adopt_the_hovered_film_in_the_host`);
    // every other hover film is relaunched in the pin's host behind the frozen hover, and the
    // tick's handover is the only visible swap (`pin_playback::begin_the_adopted_film_in_the_host`,
    // `pin_film_host::settle_pin_handover`). Preview-window pin: `take_down_the_pin_film_host`
    // below drops any host left by a pin that just left this window (top-level player windows are
    // placed by `place_pinned_siblings` -> `ensure_pinned_sibling_box`).
    let the_hover_host = pin_is_its_own_window()
        .then(pinned_path)
        .flatten()
        .and_then(|path| hover_film_host::the_hover_film_to_adopt(&path));
    let adopts_the_hover_host = the_hover_host.is_some();
    {
        let path = pinned_path();
        let route = path.as_deref().map(video_route);
        note_pin_trace!(
            "take-up path {} own {} adopt_host {} route {:?} host {} pid {}",
            path.as_deref()
                .map(pin_trace::path_name)
                .unwrap_or_else(|| "-".to_string()),
            pin_is_its_own_window() as u8,
            adopts_the_hover_host as u8,
            route,
            pin_film_host::film_host().is_some() as u8,
            VIDEO_PID.load(Ordering::SeqCst),
        );
    }
    unsafe {
        if pin_is_its_own_window() {
            if !adopts_the_hover_host {
                pin_film_host::take_up_the_pin_film_host(None);
                if begin_the_adopted_film_in_the_host() {
                    with_pin(|pin| pin.chrome = PinChrome::hidden());
                    pin_film_host::arm_pin_handover();
                    // Chrome hidden, handover armed: paint now, but `pin_film_host::settle_pin_handover`
                    // is what shows the pin once the hosted player proves a frame (or fails/times out).
                    render_pinned_preview_at(hwnd, window.0, window.1);
                    return;
                }

                // A fresh host has no picture yet; showing it would expose the desktop through the
                // band. Kept hidden while the hover stands as placeholder; the handover shows the
                // pin when the host draws, and a player that never draws fails the wait
                // (`pin_film_host::settle_pin_handover`, `the_pin_is_owed_its_first_picture`).
                if created_now && pin_film_host::the_pin_is_owed_its_first_picture() {
                    with_pin(|pin| pin.chrome = PinChrome::hidden());
                    pin_film_host::arm_pin_handover();
                    render_pinned_preview_at(hwnd, window.0, window.1);
                    return;
                }
            }
        } else {
            pin_film_host::take_down_the_pin_film_host();
        }
    }

    // ORDER: promote the live hover host before `render_pinned_preview_at`, so the single render
    // paints the hit-testable band over the film it just adopted (no black/still cover).
    if let Some(host) = the_hover_host {
        adopt_the_hovered_film_in_the_host(host);
    }

    // CONTRACT: a failed paint returns without showing only when the window has no earlier frame
    // of its own (`created_now || !on_the_screen`); a window already on screen keeps its last frame
    // and is shown whatever the paint answered. A down window (cold pin held for its first frame)
    // holds the stand-in surface, so it stays down; the tick's restore asks again
    // (`the_pin_owes_a_show`).
    if !render_pinned_preview_at(hwnd, window.0, window.1) && (created_now || !on_the_screen) {
        return;
    }

    // ORDER: place the engine page / owed PDF viewer before the show below, so a first show
    // already carries the page/thumbnail in the band instead of the pin's least pixel over the
    // desktop. The call at the end of this function re-points and raises for a page that runs
    // once the pin stands over it (`place_pinned_siblings`, `pin_page_thumbnail`).
    if engine_page_in_the_band().is_some() || the_bands_pdf_viewer_is_owed() {
        place_pinned_siblings();
    }

    // Band = `band_place()`: `HWND_TOPMOST` when `pin_holds_the_front()` (`Always On Top` or
    // `PIN_FOLLOWING_BAND`) or a band is held (`PIN_BAND_HELD`, `PIN_STEP_BAND_HELD`), else
    // `HWND_NOTOPMOST`. The ordinary branch is no raise (`HWND_NOTOPMOST` asks for the place the
    // window already has) but is the one thing that takes the topmost band off a window the Shell
    // was drawing as a hover's. The band is the pair's: `place_the_pin_in_the_band` moves the
    // host that owns this chrome (and re-asks when the desktop ignores `HWND_TOPMOST`); the
    // `SetWindowPos` below carries `SWP_NOZORDER` so it adds no z-order write.
    unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, band_place()) };
    let _ = SetWindowPos(
        hwnd,
        HWND::default(),
        window.0,
        window.1,
        width,
        height,
        SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
    );

    // Front of the ordinary band: a window that was off screen (`!on_the_screen`, e.g. restored
    // from the taskbar button or bubble) is at the bottom of the z-order, behind everything opened
    // over it since it went down; a window on screen is raised when the front is the pin itself or
    // a listing (`crate::shell::explorer_hook::the_front_is_a_listing` — a pick is clicked in a
    // listing, and a swap does not move the pair). Any other front leaves the pin where the user's
    // clicks put it. `HWND_NOTOPMOST` above is a place, not a raise (see
    // `take_the_band_and_give_it_back`).
    let the_front_is_the_pin_or_a_listing = {
        let front = unsafe { GetForegroundWindow() };
        front == hwnd || crate::shell::explorer_hook::the_front_is_a_listing()
    };
    if !pin_always_on_top() && (!on_the_screen || the_front_is_the_pin_or_a_listing) {
        // A following pin (`PIN_FOLLOWING_BAND`) or one holding a band for a press/arrival
        // (`PIN_BAND_HELD`) keeps the band the placement above put it in instead of flipping: the
        // topmost band is the only order the listing's activation or popups cannot go over, and
        // the first frame must not land in the ordinary band (`pin_holds_the_band_to_follow`,
        // `hold_the_band_for_the_arrival`).
        if PIN_FOLLOWING_BAND.load(Ordering::SeqCst) || PIN_BAND_HELD.load(Ordering::SeqCst) {
            note_pin_trace!("show: the pin keeps the band it holds over the listing");
        } else if showing_takes_the_band_to_appear(on_the_screen)
            || (on_the_screen && pin_is_its_own_window() && the_front_is_the_pin_or_a_listing)
        {
            // Own-window pin appearing or at the front: a process without the foreground cannot
            // use `HWND_TOP` (the call reports success and the window stays put), so the topmost
            // band is taken and given straight back (`showing_takes_the_band_to_appear`,
            // `take_the_band_and_give_it_back`). On top at the moment it appears, an ordinary
            // window from the next click on; `Pin Mode → Always On Top` is the only setting that
            // keeps a pin over other programs.
            take_the_band_and_give_it_back(hwnd, "the pin appeared");
        } else {
            // Preview-window (stand-in) pin: plain `HWND_TOP` raise; the press that landed on the
            // tool window already brought it forward (`pin_is_its_own_window`).
            let _ = SetWindowPos(
                hwnd,
                HWND_TOP,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
            );
        }
    }
    // ORDER: pair's `WS_EX_APPWINDOW` bits before the show that makes the Shell list the pair.
    // With a film/model host, the host wears the button while up and the chrome while the host is
    // down (an owned window of a hidden owner wears none); current `IsWindowVisible(host)` is
    // passed (`pin_film_host::the_button_follows_the_screen`). A preview-window pin has no own
    // window here: its stand-in button is `show_pin_taskbar()` below.
    if pin_is_its_own_window() {
        unsafe {
            let host_is_up =
                pin_film_host::film_host().is_some_and(|host| IsWindowVisible(host).as_bool());
            pin_film_host::the_button_follows_the_screen(host_is_up);
        }
    }
    let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
    note_pin_trace!(
        "show hwnd {:?} handover {} visible {} rect {:?}",
        hwnd,
        adopts_the_hover_host as u8,
        unsafe { IsWindowVisible(hwnd).as_bool() } as u8,
        window,
    );

    // GOTCHA: re-apply the pin's box now that `ShowWindow` restored the iconic window (its restore
    // lands at the box it went down in, not the take-up's new box). `SetWindowPos` rather than a
    // second show, so the window is on screen while placed. Skipped when the window came back
    // maximized (`IsZoomed`): that box is the display's, and only
    // `pin_geometry.rs::toggle_pin_maximized` decides the form.
    if iconic && !unsafe { IsZoomed(hwnd) }.as_bool() {
        let _ = SetWindowPos(
            hwnd,
            HWND::default(),
            window.0,
            window.1,
            width,
            height,
            SWP_NOZORDER | SWP_NOACTIVATE,
        );
    }

    // Trace the rect the window really landed at (read back: placement is a request) and what is
    // above it, once per show (`pin_trace::asked`, `pin_trace::what_is_above`).
    if pin_trace::asked() {
        let mut placed = RECT::default();
        // SAFETY: hwnd is this app's own window; `GetWindowRect` only reads its rect.
        let _ = unsafe { GetWindowRect(hwnd, &mut placed) };
        note_pin_trace!(
            "pin window: {}",
            pin_trace::a_box((placed.left, placed.top, placed.right, placed.bottom))
        );
        // Once per show: where the show left the pin over the desktop (`pin_trace::what_is_above`).
        note_pin_trace!("pin above: {}", pin_trace::what_is_above(hwnd));
    }

    // INVARIANT: this function never asks for the foreground (test
    // `a_pin_that_arrives_is_never_asked_for_the_foreground`). The band puts the pin in front
    // (`band_place`, `pin_holds_the_front`, `showing_takes_the_band_to_appear`,
    // `take_the_band_and_give_it_back`); the keyboard is the press's to give (`pin_take_focus`).

    // The hover goes now that the pin is painted and shown: own-window pin with a visible preview
    // places it behind the visible film host (or the pin) and defers `SW_HIDE` one frame
    // (`schedule_deferred_preview_hide`); a preview already down cancels a pending hide and drops
    // its layered surface (`forget_layered_surface`).
    let preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let preview_up = unsafe { preview != 0 && IsWindowVisible(HWND(preview as *mut _)).as_bool() };
    if pin_is_its_own_window() && preview != 0 && preview != hwnd.0 as isize {
        if preview_up {
            // Defer SW_HIDE by 1 frame (~16ms) behind the pin/host so DWM commits the layered
            // pin + WS_CLIPCHILDREN strips before the hover surface disappears.
            let below = pin_film_host::film_host()
                .filter(|host| unsafe { IsWindowVisible(*host).as_bool() })
                .unwrap_or(hwnd);
            schedule_deferred_preview_hide(HWND(preview as *mut _), below);
        } else {
            cancel_deferred_preview_hide();
            forget_layered_surface(preview);
        }
    } else if preview == hwnd.0 as isize {
        cancel_deferred_preview_hide();
    }

    show_pin_taskbar();
    // Info Panel appears with the shown/laid-out pin (`pin_info_panel::sync`).
    pin_info_panel::sync();

    // Click/hand trace (`crate::app::seam::note_a_pin_click`, written only when
    // `RHP_HOOK_TRACE`/`RHP_PIN_TRACE` is set): box -> on-screen span, whether this take-up created
    // the window, and whether a hover was up to hand over from (`preview_up`).
    crate::app::seam::note_a_pin_click(format!(
        "SHOW own {} created {} span {}us box {:?} preview_up {}",
        pin_is_its_own_window() as u8,
        created_now as u8,
        started.elapsed().as_micros(),
        window,
        preview_up as u8,
    ));

    // ORDER: re-place band siblings last for engine pages and an owed PDF viewer: the show above
    // does not carry those windows, and one left behind is covered by whatever the pin is now over.
    // Every other kind's caller places its siblings itself (`place_pinned_siblings`).
    if engine_page_in_the_band().is_some() || the_bands_pdf_viewer_is_owed() {
        place_pinned_siblings();
    }
}

/// How long after a pick the pin keeps answering for the front of its band; the `band_until` clock
/// for a pick press and the band half of an arrival hold (`PinFrontOwed`).
/// UNIT: ms, 250 (`Duration::from_millis(250)`).
///
/// The pick reaches the loop from the low-level hook before the listing's window sees the click,
/// and the listing is activated after the click reaches it. Every tick inside the grace asks
/// whether the pin still stands over the listing and raises it again if not (`keep_pin_at_the_front`).
/// The same clock gives back a band held for a press (`PIN_BAND_HELD`): released when this long has
/// passed since the press, never on the foreground's word — Windows sets the foreground before
/// raising the window it names (`give_the_band_back`). An arrival's answer clock is the longer
/// `A_PRESS_BAND_IS_HELD_FOR`; during an arrival hold the held pin key pushes `band_until` forward
/// each tick while down (`src/ui/preview_window/event_loop.rs`).
///
/// WHY 250 ms: the tick a static pin wakes on is `STATIC_PIN_WAIT_MS` (50 ms), so the grace spans
/// several ticks rather than the few ms an activation takes.
/// GOTCHA: a window activated later than this after a pick stays over the pin; raise if a listing
/// turns out to take longer than this to answer a click.
pub(super) const PIN_RAISE_GRACE: Duration = Duration::from_millis(250);

/// Longest time an arrival hold lasts: `PinFrontOwed::until` for an arrival (`the_arrival_debt_at`)
/// and the bound on the held pin-key tick pushing `band_until` forward.
/// UNIT: secs, 2 (`Duration::from_secs(2)`).
///
/// WHY: `PIN_RAISE_GRACE` covers a click's activation when the click is over by the time the loop
/// reads it, but a mouse pin key is not: Explorer's answer (row selected, listing activated) is
/// dispatched from Explorer's thread whenever it gets to it. While the pin key is down during an
/// arrival hold, each tick sets `band_until = now + PIN_RAISE_GRACE`, so the band is kept while the
/// hand is on the key and its grace starts at key-up (`the_pin_key_is_down`, `a_pin_is_still_arriving`
/// in `src/ui/preview_window/event_loop.rs`).
///
/// WHY bounded: a release Windows never delivers (caret taken away mid-click, hook reloaded under
/// the hand) would leave the button bit set and the pin in the topmost band for the rest of its
/// life with `Always On Top` off. After this long `a_pin_is_still_arriving` is false, the push
/// stops, and `keep_pin_at_the_front` ends the debt and gives the band back at `until`.
pub(super) const A_PRESS_BAND_IS_HELD_FOR: Duration = Duration::from_secs(2);

/// Whether no press holds the topmost band any more: `true` when `debt` is `None` or
/// `now >= debt.band_until`.
///
/// CONTRACT: asks `band_until` (when the band may leave the topmost band), not `until` (when the
/// answer/debt ends); the two differ for an arrival hold and an extended pick grace (`PinFrontOwed`).
/// Callers: the tick's following-band settle (`settle_the_following_band`), the demotion gate and
/// the band repair (`src/ui/preview_window/event_loop.rs`). Asking `until` instead would keep the
/// pin over every program for the whole of a click's answer.
pub(super) fn the_band_is_nobodys(debt: Option<PinFrontOwed>, now: Instant) -> bool {
    debt.is_none_or(|owed| now >= owed.band_until)
}

/// Whether every window of the pin stands over `window`: the chrome (`hwnd`) and the window that
/// carries the pair's band (`pin_film_host::the_pin_window_that_holds_the_band` — the film/model
/// host when the chrome is owned, else `hwnd`).
///
/// CONTRACT: `true` when `window == hwnd || window == band_holder`; else `pin_stands_over(hwnd,
/// window)` and, when the host is another window, `pin_stands_over(band_holder, window)`.
/// WHY both: the pair is two windows placed in two steps (`place_pair_in_band_atomic` commits one
/// HDWP transaction, falls back to two `SetWindowPos` calls), so a listing the Shell activates
/// between them lands between chrome and picture; asking the chrome alone would read that state
/// as "the pin is over the listing" while the picture sits behind it
/// (`pin_film_host::place_the_pin_in_the_band`, `keep_pin_at_the_front`).
///
/// GOTCHA: a listing that is one of the pair's own windows must answer `true`
/// (`the_listing_a_take_up_was_pressed_in` names the pin when the foreground is empty or ours).
/// Windows keeps the owned chrome above the host it owns (`pin_film_host::own_the_pin_window`;
/// `place_pair_in_band_atomic` puts the host directly behind the chrome), so the host-over-listing
/// walk for a listing that is the chrome (`pin_stands_over(band_holder, hwnd)`) reads false;
/// without the early `true` the pair would chase every tick, each chase flipping the topmost band
/// over the desktop.
pub(super) unsafe fn the_pair_stands_over(hwnd: HWND, window: HWND) -> bool {
    let band_holder = pin_film_host::the_pin_window_that_holds_the_band(hwnd);
    if window == hwnd || window == band_holder {
        return true;
    }

    if !unsafe { pin_stands_over(hwnd, window) } {
        return false;
    }

    band_holder == hwnd || unsafe { pin_stands_over(band_holder, window) }
}

/// Whether an update brings a collapsed pin back up: `pin_is_collapsed() && pin_update_enabled()
/// && pin_update_move_to_top()` (`Pin Mode → Update Preview → Move to Top`, Follow Selection on).
///
/// CONTRACT: both collapse targets — the round bubble on the desktop and the window minimized into
/// its taskbar button — are the single `pin.collapsed` fact (`collapse_pin_to_at`), so the row
/// answers any collapse, whatever kind is showing. Non-collapsed pins are not this road's (they go
/// through `raise_pinned_preview`). Callers: the pick road in `src/ui/preview_window/event_loop.rs`
/// (`the_pin_comes_back` -> `pin_return_owed`) and `bring_a_put_away_pin_back`.
///
/// WHY `pin_update_enabled()` too: the tray greys `Move to Top` out while Follow Selection is off
/// (`src/shell/tray/menus.rs::pin_menu`), and a pick the switch refuses is no update — a bubble
/// keeps holding it (`pin_bubble_pick`).
pub(super) fn an_update_brings_a_put_away_pin_back() -> bool {
    pin_is_collapsed() && pin_update_enabled() && pin_update_move_to_top()
}

/// Bring a collapsed pin back up on the file an update names and place it in front of the window
/// the file was picked in, for `Pin Mode → Update Preview → Move to Top` (see `raise_pinned_preview`
/// for the same row's answer to a pin that is up).
///
/// CONTRACT: `false` unless `an_update_brings_a_put_away_pin_back()` and
/// `pinned_path().as_deref() == Some(named)`; else `restore_pin(&Win32PinWindow,
/// PinRestore::Update)` then `unsafe raise_pinned_preview(pinned_window(), false)`; returns
/// `!pin_is_collapsed()`.
///
/// WHY the named file must already be on the window: the read/decode is a thread's, and a window
/// painted from the file it holds before the new frame lands (`show_pinned_window`) would show the
/// previous file first — the flash between the two images. The loop owes the return at the pick
/// and answers it in the take-up of the file (`install_pinned_media`, the `PreviewMessage::Pin`
/// arm in `src/ui/preview_window/event_loop.rs`), where `pinned_path()` is already `named`. A
/// file the pin cannot show never becomes `pinned_path()`: the pin stays away and the debt waits
/// for the next showable take-up (`pin_return_owed`, `PinSwap::Refused` in
/// `src/ui/preview_window/event_loop.rs`).
///
/// ORDER: restore first, raise second — an off-screen window has no z-order place to be raised
/// from, and the show leaves it where it went down. The raise is this door's own because
/// `PinRestore::Update` takes no focus and leaves an own-window pin where the show's band flip put
/// it: `raise_pinned_preview` flips the band for own-window pins (`take_the_band_and_give_it_back`,
/// skipped when the pin already holds the foreground) or calls `put_pin_at_the_front` for stand-in
/// kinds. With `Always On Top` off, an own-window pin's `show_pinned_window` already flipped the
/// band on appearance and `raise_pinned_preview` flips it again in the same tick with no paint
/// between — the price of one road for both kinds that does not come back behind the listing.
///
/// The keyboard stays in the listing (`PinRestore::Update`); `Always On Top` is the setting's.
pub(super) fn bring_a_put_away_pin_back(named: &Path) -> bool {
    if !an_update_brings_a_put_away_pin_back() {
        return false;
    }

    // The named file must already be on the window: `install_pinned_media` writes the path and the
    // media together, so a pin naming `named` is a pin showing it; a pick ahead of its load has
    // nothing here to come back on.
    if pinned_path().as_deref() != Some(named) {
        return false;
    }

    restore_pin(&Win32PinWindow, PinRestore::Update);

    // SAFETY: hwnd is this app's own pin window; `raise_pinned_preview` only reads the z-order and
    // places it in the band the settings ask for.
    unsafe { raise_pinned_preview(pinned_window(), false) };

    !pin_is_collapsed()
}

/// The tray's `Restore Pin Mode Window` row (`tray.pin_restore`): bring the standing pin back over
/// everything in either state, without ending it or changing what it shows
/// (`PreviewMessage::PinRestore`, sent by `src/shell/tray/commands/restore.rs::restore_pin_mode`).
///
/// CONTRACT:
/// - collapsed (`pin_is_collapsed()` — bubble or taskbar stand-in): `restore_pin(window,
///   PinRestore::Pressed)` and return. That press road clears the collapse, hides the stand-in,
///   shows the window on its file, restores the film host and page, and takes front + keyboard
///   (`pin_take_focus`). A tray row is this app's own press and names the pin, so it takes this
///   road rather than `PinRestore::Update`.
/// - up: if `the_pin_window_is_down(hwnd)` (`Show Desktop`, hidden, or a chrome-owned pin whose
///   host went down) -> `show_pinned_window(hwnd)`; `pin_film_host::bring_the_film_back()`;
///   `place_pinned_siblings()`; `pin_take_focus(hwnd, window)`; then, when `!pin_always_on_top()`
///   and `GetForegroundWindow() != hwnd`, `take_the_band_and_give_it_back` and
///   `place_pinned_siblings()` again.
///
/// The file, playhead and box are what the collapse left: a pin that was never away is not laid
/// out again.
pub(super) fn restore_the_pin_from_the_tray(window: &dyn PinWindow) {
    if !pinned() {
        return;
    }

    // ORDER: read the collapse state before `restore_pin`, which clears it.
    if pin_is_collapsed() {
        restore_pin(window, PinRestore::Pressed);
        return;
    }

    let hwnd = pinned_window();
    if hwnd.is_invalid() {
        return;
    }

    // SAFETY: every handle below is this app's own window; the calls only show it, place it, or
    // ask it to take the keyboard.
    unsafe {
        if the_pin_window_is_down(hwnd) {
            show_pinned_window(hwnd);
        }

        // Film host back live rather than the Shell's cached still (`pin_film_host::bring_the_film_back`).
        pin_film_host::bring_the_film_back();
        place_pinned_siblings();

        pin_take_focus(hwnd, window);

        // Front when the pin is not in the topmost band: an ordinary window is brought forward by
        // `pin_take_focus`'s activation; if that was refused (this app's menu held input too long,
        // or the `AllowSetForegroundWindow` grant was spent before the message landed), the band
        // flip is not refused (`take_the_band_and_give_it_back`,
        // `src/shell/tray/commands/restore.rs`).
        if !pin_always_on_top() && GetForegroundWindow() != hwnd {
            take_the_band_and_give_it_back(hwnd, "the tray's Restore Pin Mode row");
            place_pinned_siblings();
        }
    }
}
/// Place a pinned window at the front of the band it may stand in, without taking the keyboard or
/// moving it: `Pin Mode → Update Preview → Move to Top`'s raise for an update, a press in the
/// listing, an arrival and the pick chase.
///
/// CONTRACT: no-op while `pin_is_collapsed()` or `!pin_update_move_to_top()` (a collapsed pin has
/// no window; `bring_a_put_away_pin_back` brings it back first). Own-window pin: `Always On Top`
/// -> no-op; `keep_the_band` -> place in the topmost band if not already there, then store
/// `PIN_BAND_HELD` (ORDER: flag after placement, `band_place` reads it); else when
/// `GetForegroundWindow() != hwnd` -> `take_the_band_and_give_it_back`; then
/// `place_pinned_siblings()` and return. Stand-in pin: `put_pin_at_the_front(hwnd)`.
///
/// WHY the switch is read here: `put_pin_at_the_front` does not ask it, so a press on the pin itself
/// (`src/ui/preview_window/pin_drag.rs::settle_pinned_press`) raises regardless of `Move to Top`,
/// while update/arrival/chase raises honour it. Callers: `PreviewMessage::PinUpdate` and
/// `PinPress` (`src/ui/preview_window/event_loop.rs`), `note_the_pin_arrived`,
/// `keep_pin_at_the_front`, `bring_a_put_away_pin_back`.
///
/// `keep_the_band`: passed `true` by `PreviewMessage::PinPress`, `note_the_pin_arrived`, and
/// `keep_pin_at_the_front` while `PIN_BAND_HELD` is set (`PreviewMessage::PinUpdate` passes
/// `pin_front_owed.is_some()`; `bring_a_put_away_pin_back` passes `false`). A listing press is
/// read off the hook before the click's activation reaches the listing, and an ordinary window
/// cannot stay over that activation; the topmost band can (no activation is put over it).
/// Own-window pins only: a stand-in ignores `keep_the_band` and goes through
/// `put_pin_at_the_front` (following band kept there, otherwise band taken and given back).
///
/// INVARIANT: the held band is given back on the press's clock (`band_until`, `PIN_RAISE_GRACE`;
/// pushed per tick while the pin key is still down during an arrival hold, bounded by
/// `A_PRESS_BAND_IS_HELD_FOR`) and never on the foreground's word: Windows sets the foreground
/// before raising the window it names (`keep_pin_at_the_front`, `give_the_band_back`).
/// `PIN_BAND_HELD` is cleared by `take_the_band_and_give_it_back` and first in
/// `give_the_band_back`, so no road that ends the grace leaves the band held.
pub(super) unsafe fn raise_pinned_preview(hwnd: HWND, keep_the_band: bool) {
    if pin_is_collapsed() || !pin_update_move_to_top() {
        return;
    }

    // Own-window pin: `HWND_TOP` is refused to a process without the foreground (the listing
    // holds it), so with `Always On Top` off the band is the raise — taken and given straight back
    // (`take_the_band_and_give_it_back`; kept there when `PIN_FOLLOWING_BAND`), or held when
    // `keep_the_band` (press road). Skipped when the pin already holds the foreground: a band flip
    // there is a flicker for a question Windows already answered. `Always On Top` pins keep their
    // setting band (no-op here). `place_pinned_siblings` runs for every branch.
    if pin_is_its_own_window() {
        if !pin_always_on_top() {
            if keep_the_band {
                // CONTRACT: band taken and held (`PIN_BAND_HELD`), not given back: the pick's
                // click activates the listing after this raise, and no ordinary window can stay
                // over that activation. Placed only when the pin does not already hold the band.
                if !window_holds_the_topmost_band(hwnd) {
                    // GOTCHA: the desktop can answer `HWND_TOPMOST` without applying it; the
                    // helper re-asks (`HWND_NOTOPMOST` then `HWND_TOPMOST`) when the pair is not
                    // topmost (see `pin_film_host::place_the_pin_in_the_band`).
                    unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST) };
                }

                // ORDER: flag stored after the placement. `band_place` reads it for the pick's
                // own show, which would otherwise put the pin back in the ordinary band before
                // the click it is held for lands (see `PIN_BAND_HELD`).
                PIN_BAND_HELD.store(true, Ordering::SeqCst);
            } else if GetForegroundWindow() != hwnd {
                take_the_band_and_give_it_back(hwnd, "a preview update");
            }
        }
        // Siblings stand in the pin's band (engine page, PDF viewer, film/model) and are placed
        // again after the raise; a page the engine draws holds its own band (see
        // `place_pinned_siblings`).
        place_pinned_siblings();
        return;
    }

    put_pin_at_the_front(hwnd);
}

/// Put a pinned window at the front of the band it may stand in, without taking the keyboard
/// and without moving it.
///
/// WHY the band: `HWND_TOP` is refused to a process not in the foreground (the pick arrives
/// while the listing holds it), leaving the pin where it was. The topmost band is not subject to
/// that refusal: take `HWND_TOPMOST` and give it straight back with `HWND_NOTOPMOST`, which
/// lands the pin at the front of the ordinary band. An `Always On Top` pin already holds the
/// band: one placement (`pin_holds_the_front`).
///
/// A press is the other caller (`src/ui/preview_window/pin_drag.rs::settle_pinned_press`):
/// Windows refuses `SetForegroundWindow` to a process whose windows another window has put
/// behind, so the press would leave the pin behind. The keyboard still arrives because
/// `pin_take_focus` clears `WS_EX_NOACTIVATE` before `SetFocus`
/// (`src/ui/preview_window/pin_model.rs::pin_set_focusable`).
///
/// The keyboard is not taken and the window is not moved: every placement uses
/// `SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE`. Siblings in the pin's band are placed again after
/// the raise (`place_pinned_siblings`).
pub(super) unsafe fn put_pin_at_the_front(hwnd: HWND) {
    note_the_place(hwnd, "raise");
    // Own-window pin: left to Windows — a press on it activates it, and a press that names no
    // file is answered by the lowering, not here (see `lower_pinned_preview`). Exception below: a
    // running engine page stands in front of the pin, so the press lands on the page. Everything
    // after this branch is for stand-in kinds drawn in the preview's window, which the Shell
    // never raises on a click.
    if pin_is_its_own_window() {
        // Running page: Windows activates the pin on the click, but with `Always On Top` off the
        // pair can stay behind the foreground, so the pin comes forward only by the band flip a
        // process without the foreground can make (`take_the_band_and_give_it_back`). Skipped when
        // the pin already holds the foreground (the click already raised it). Every other
        // own-window kind is left to Windows: a page the pin draws is the pin's own point to win
        // (see `a_running_page_holds_the_band`,
        // `src/ui/preview_window/paint.rs::a_pages_band_is_hit_testable`).
        if a_running_page_holds_the_band() && !pin_always_on_top() && GetForegroundWindow() != hwnd
        {
            note_the_place(
                hwnd,
                "raise: a running page takes the band and gives it back",
            );
            take_the_band_and_give_it_back(hwnd, "a press on a running page");
        } else {
            note_the_place(hwnd, "raise: left to Windows, a press activated it");
        }

        // A running page is a window of its own in front of the pin; placing siblings after the
        // raise puts the page back above the pin — the only order leaving chrome and page both on
        // top (see `place_pinned_siblings`).
        place_pinned_siblings();
        return;
    }

    // Stand-in pin (drawn in the preview's window). `pin_holds_the_front()` =
    // `pinned() && (pin_always_on_top() || PIN_FOLLOWING_BAND)`: it keeps the topmost band
    // instead of taking and giving it back.
    // Following the listing: latch `PIN_FOLLOWING_BAND` here so every placement until the tick
    // gives it back asks the band (`band_place`); a band given straight back is an ordinary
    // window that Everything's topmost tooltip and the click's activation cover a tick later
    // (see `pin_holds_the_band_to_follow` and `settle_the_following_band`).
    if pin_holds_the_band_to_follow() {
        PIN_FOLLOWING_BAND.store(true, Ordering::SeqCst);
    }
    if pin_holds_the_front() {
        note_the_place(hwnd, "raise: the band is kept over the listing");
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST) };
        place_pinned_siblings();
        settle_pinned_mpv_ontop();
        return;
    }

    // Ordinary band: the band is the only way to the front of it for a process without the
    // foreground (see `take_the_band_and_give_it_back`).
    note_the_place(hwnd, "raise: the band taken and given back");
    take_the_band_and_give_it_back(hwnd, "a press");
    place_pinned_siblings();
}

/// Trace where a pin was placed, or why it was not, to stderr (`seam: pin <hwnd> <what>`) when
/// `RHP_SEAM_TRACE` is set. The reason a placement did not happen is recorded nowhere else (see
/// `put_pin_at_the_front` and `lower_pinned_preview`).
fn note_the_place(hwnd: HWND, what: &str) {
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: pin {} {what}", hwnd.0 as isize);
    }
}

/// Put a pinned window back where the user's own clicks had it: behind the window the press was
/// made in, and out of the topmost band a pin that owes the front stands in.
///
/// `window` is the press's window, handed in rather than read: the caller knows the moment the
/// press was read, and a test can name its own window. `HWND_NOTOPMOST` alone would put the pin
/// at the front of the ordinary band, over the window it must go behind, so the pin is placed
/// directly below `window`. An invalid window is no place to go behind, but a pin in the topmost
/// band still gives the band back (see below).
///
/// ORDER: band first, then place. A topmost window cannot be put under an ordinary one, so a pin
/// holding the topmost band is first put back in the ordinary band and only then placed below
/// `window`.
///
/// Left alone: a collapsed pin (no band), an `Always On Top` pin (its band is the setting's), a
/// window equal to the pin itself (a press on the pin is not a press in the listing), and a pin
/// already behind `window` when it holds no band. `Move to Top` is not asked: that row governs
/// whether an update raises the pin, and a pin with it off still goes behind the press's window
/// (see `a_pin_follows_the_listings_picks` for the press road's use of the same setting).
///
/// What stands in the pin's band goes under the pin too: a film is placed by
/// `place_pinned_siblings` / `player_insert_after` after being taken out of the topmost band if
/// it held one; an engine page is taken out of the band and inserted below the same `place`
/// window (above the pin, not below it: a browser surface behind a layered window composites
/// black; see `src/engines/webview_preview/host.rs::Host::put_window`). The next raise puts both
/// back where the band asks (`place_pinned_siblings`).
pub(super) unsafe fn lower_pinned_preview(hwnd: HWND, window: HWND) {
    // Why this road handles own-window pins too: the Shell puts an ordinary window behind the one
    // a click activates, but a click in the already-active window reorders nothing. Explorer is
    // the foreground window while the user works in it, so a press on its toolbar, tree or row
    // gap left the pin standing over the listing. The pin's own window is activatable, so a click
    // on the pin brings it back (see `src/ui/preview_window/pin_model.rs::pin_set_focusable`).
    // A press that named no file ends the band a press took: with `Always On Top` off, a pin over
    // the listing the user is working in is what the setting must never mean. `Always On Top`
    // keeps its setting band (early return above); `PIN_FOLLOWING_BAND` is cleared below and the
    // tick gives the following band back on the press's own clock (`settle_the_following_band`).
    // `Move to Top` is not asked here: the press road keeps a file press in a followed listing
    // from lowering (`PIN_FOLLOWS_THE_LISTING` in `src/app/seam.rs` is about `Update Preview`),
    // while a press that named no file or landed outside that listing lowers an ordinary pin
    // whatever the row says (see `a_pin_follows_the_listings_picks`).
    if pin_is_collapsed() || pin_always_on_top() {
        note_the_place(hwnd, "lower: kept where it is by the settings and its box");
        return;
    }

    PIN_FOLLOWING_BAND.store(false, Ordering::SeqCst);

    if window == hwnd {
        note_the_place(hwnd, "lower: the window asked for is the pin itself");
        return;
    }

    // GOTCHA: a press inside a listing lands on a child (tree, rows, toolbar); placing the pin
    // behind a child is a no-op. Map to the frame first (`src/shell/window_classes.rs::the_frame_of`;
    // an invalid handle returns itself).
    let window = crate::shell::window_classes::the_frame_of(window);

    // ORDER: `PIN_BAND_HELD` cleared here, after the collapsed / `Always On Top` /
    // `window == hwnd` early returns and before any placement or `PIN_FRONT_OWED` decision below:
    // a press that named no file ends the hold, and every later placement asks the setting again.
    PIN_BAND_HELD.store(false, Ordering::SeqCst);

    let topmost = window_holds_the_topmost_band(hwnd);

    // A topmost window (taskbar, tooltip, another app's band window) is no place to go behind: a
    // pin under the taskbar is still over every ordinary window, including the listing. Go behind
    // the front-most ordinary window instead (`front_ordinary_window`).
    let pressed_topmost = !window.is_invalid() && window_holds_the_topmost_band(window);
    let place = if pressed_topmost {
        front_ordinary_window(hwnd)
    } else {
        window
    };

    if !topmost && !pressed_topmost && (place.is_invalid() || !pin_stands_over(hwnd, place)) {
        // Already behind it, or no window to go behind at all: there is no band to give back, and
        // requesting the front of the ordinary band would put the pin back over the listing.
        //
        // GOTCHA: a desktop press is handed in as a null `HWND`, not the desktop handle: the
        // desktop sits below the wallpaper, so a pin put behind it cannot be clicked back. The
        // callers map `Progman`/`WorkerW` to null (`PreviewMessage::PinNoPick` arm and the
        // `take_the_pin_behind_ask` road in `src/ui/preview_window/event_loop.rs`).
        // `PIN_FRONT_OWED` is cleared here too: a front left owed would tick a grace to undo a
        // press already answered.
        PIN_FRONT_OWED.store(false, Ordering::SeqCst);
        note_the_place(hwnd, "lower: already behind it, or no window to go behind");
        return;
    }

    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    note_the_place(hwnd, "lower: going behind the window the user is in");
    // ORDER: band before place. Both are asked of the pair's band-holding window: Windows carries
    // owned chrome with its host, so the film and chrome move together (see
    // `pin_film_host::place_the_pin_in_the_band`).
    if topmost {
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_NOTOPMOST) };
    }

    if !place.is_invalid() {
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, place) };
    }

    let kind = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type));
    match kind {
        Some(MediaType::Video) => {
            // A film holding the topmost band (player `--ontop`, or the band the pin owed) is
            // taken out first: the place below an ordinary pin has no topmost window in it, and a
            // film left in the band floats over the listing the pin went behind.
            let film = VIDEO_HWND.load(Ordering::SeqCst);
            if film != 0 {
                let film = HWND(film as *mut _);
                if window_holds_the_topmost_band(film) {
                    let _ = SetWindowPos(
                        film,
                        HWND_NOTOPMOST,
                        0,
                        0,
                        0,
                        0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                    );
                }
            }
            place_pinned_siblings();
            settle_pinned_mpv_ontop();
        }
        Some(MediaType::EngineSvg) | Some(MediaType::EngineFont) => {
            let page = webview_preview::showing_hwnd();
            if page != 0 {
                let page = HWND(page as *mut _);
                if window_holds_the_topmost_band(page) {
                    let _ = SetWindowPos(
                        page,
                        HWND_NOTOPMOST,
                        0,
                        0,
                        0,
                        0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                    );
                }
                // Below the same window the pin went below, asked after it, and only when `place`
                // is valid: inserting a window directly below `place` puts it directly above the
                // pin, where a page stands. Below the pin instead would blend the browser surface
                // through the band's hole (black; see
                // `src/engines/webview_preview/host.rs::Host::put_window`).
                if !place.is_invalid() {
                    let _ = SetWindowPos(
                        page,
                        place,
                        0,
                        0,
                        0,
                        0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                    );
                }
            }
        }
        _ => {}
    }
}

/// The front a pin still owes after a pick, take-up or restore: when the answer stops being owed
/// (`until`), when the band the press took goes back (`band_until`), the listing the click was
/// made in, and whether this debt carries an arrival hold.
///
/// WHY the listing travels with the debt: the foreground on a later tick is whatever the user
/// moved to (another program, another folder window), and a pin raised over a window the user
/// chose is what `Always On Top` off must never do. The listing is the window the click landed
/// in, recorded where the press was read (see `PIN_RAISE_GRACE` and `keep_pin_at_the_front`).
///
/// CONTRACT: the band is the press's to give back, not the answer's. With the listing's
/// activation still on its way, the band is the only place a front can be kept; the roads that
/// end the debt in `keep_pin_at_the_front` release it through `give_the_band_back`, and a
/// no-file press clears the debt and lowers through `lower_pinned_preview`.
/// `extend_pin_front_owed` moves `until` only; `band_until` is moved only by the held pin-key
/// tick during an arrival hold (`src/ui/preview_window/event_loop.rs`).
#[derive(Clone, Copy)]
pub(super) struct PinFrontOwed {
    /// When the answer stops being owed: press time + `PIN_RAISE_GRACE` for a pick, + the long
    /// `A_PRESS_BAND_IS_HELD_FOR` for an arrival; moved on (max) by `extend_pin_front_owed`.
    pub(super) until: Instant,
    /// When the band the press took goes back: set with the press, `PIN_RAISE_GRACE` ahead of it
    /// (an arrival also starts here, not on `until`). Never moved by `extend_pin_front_owed`; the
    /// held pin-key tick pushes it forward during an arrival hold only (`the_pin_key_is_down` in
    /// `src/ui/preview_window/event_loop.rs`). A file's read may outlast the grace, and the answer
    /// keeps chasing after the band is gone, but the band never follows the hand through a folder
    /// (see `keep_pin_at_the_front` and `give_the_band_back`).
    pub(super) band_until: Instant,
    pub(super) listing: HWND,
    /// Whether this debt carries an arrival hold (long `until` = `A_PRESS_BAND_IS_HELD_FOR`)
    /// rather than a pick's own grace; see
    /// `src/ui/preview_window/event_loop.rs::the_arrival_debt_at` and `the_picks_press_debt_at`.
    /// A pick's press never shortens a live arrival hold: `until` keeps the larger value and
    /// `arriving` stays true (`the_picks_press_debt_at`). A press naming no file ends it like any
    /// other debt, so the pin goes behind the press's window (`PreviewMessage::PinNoPick`).
    pub(super) arriving: bool,
}

/// Extend an owed grace to at least `PIN_RAISE_GRACE` from now: a late file reaches the window
/// after the grace the press began, and the click answering for the listing may still be on its
/// way (see `keep_pin_at_the_front`).
///
/// CONTRACT: no debt -> nothing begun. An update with no press behind it (keys, hover) is a pick
/// no click can undo, and its raise stands on its own.
///
/// WHY only `until`: the answer is extended; the band the press held is not. Moving the band's
/// deadline with each file would hold the pin over every program while files keep being stepped
/// through (see `PinFrontOwed`).
pub(super) fn extend_pin_front_owed(owed: &mut Option<PinFrontOwed>) {
    if let Some(owed) = owed.as_mut() {
        // GOTCHA: max, never overwrite. An arrival's `until` is the long `A_PRESS_BAND_IS_HELD_FOR`
        // hold, and a file landing while it runs must not cut it down to a pick's grace: the click
        // it answers for may still be on its way (see `PinFrontOwed`).
        owed.until = owed.until.max(Instant::now() + PIN_RAISE_GRACE);
    }
}

/// The window a pin's take-up was pressed in, as far as Windows will say: the foreground window
/// when that is somebody else's, else the pin's own.
///
/// GOTCHA: the foreground cannot be used raw. A take-up's press is read the instant the hook
/// sees it, while the listing is mid-activation: a mouse press on a row can leave Explorer with
/// no foreground window (`GetForegroundWindow()` null) for a moment. A debt armed with that null
/// listing is dropped on `keep_pin_at_the_front`'s first tick (`!IsWindow(listing)`), releasing
/// the band before the activation lands and leaving the pin behind the listing.
///
/// CONTRACT: the pin itself stands in for a listing nothing named. `where_the_band_goes_back`
/// treats `foreground == pinned_window()` as nowhere else to go, so the band returns to the
/// front of the ordinary band, and `the_pair_stands_over` reads `listing == hwnd` as true, so no
/// chase raises over a window the press was not made in (see `PinFrontOwed`).
pub(super) fn the_listing_a_take_up_was_pressed_in(pin: HWND) -> HWND {
    let foreground = unsafe { GetForegroundWindow() };
    if foreground.is_invalid() || unsafe { foreground_is_ours(foreground) } {
        pin
    } else {
        foreground
    }
}

/// Per-tick answer for the front a pick's press owes: hold the band the press took until its
/// grace runs out, then leave the pin over the listing the click was made in or behind the
/// window the user moved to (see `PIN_RAISE_GRACE`, `where_the_band_goes_back` and
/// `give_the_band_back`).
///
/// CONTRACT: no raise is made once the debt is dropped (`*owed = None`) or the pair already
/// stands over the listing; a tick costs one `the_pair_stands_over` walk. `listing` comes
/// from the debt and `foreground` is handed in because a test process cannot make its own
/// window the foreground; the release question is whether `foreground` is the listing (see
/// `PinFrontOwed`).
pub(super) unsafe fn keep_pin_at_the_front(
    hwnd: HWND,
    owed: &mut Option<PinFrontOwed>,
    now: Instant,
    foreground: HWND,
) {
    let Some(PinFrontOwed {
        until,
        band_until,
        listing,
        ..
    }) = *owed
    else {
        return;
    };

    // Nothing of the answer outlives the click: the band is held across the click that made the
    // pick and released on the press's clock; once the grace runs out, or `PIN_FRONT_OWED` was
    // cleared by a press naming no file, the debt is dropped (see `PIN_FRONT_OWED`,
    // `raise_pinned_preview` and `give_the_band_back`).
    //
    // The chase: the click reaches the listing after the pick's raise, and activating it puts the
    // listing over the pin again. A pin of its own is over it from the raise until `band_until`
    // (the band leaves no window above it to activate over; see `PIN_BAND_HELD`), so the chase
    // covers stand-in kinds and own-window pins whose band was released early (see
    // `a_pick_chases_the_listing_when_the_activation_lands_after_its_raise`). An own-window pin's
    // chase passes `PIN_BAND_HELD` as `keep_the_band`, so it keeps the band only while one is
    // still held and otherwise takes and gives it back; a stand-in goes through
    // `put_pin_at_the_front`.
    //
    // `PIN_FRONT_OWED` false means the front was given back (a press that named no file): a raise
    // here would fight the hand that moved the pin. That road hands `foreground` straight to
    // `give_the_band_back` as the window to go behind whether or not it is the listing, unlike
    // every other release here (`where_the_band_goes_back`).
    //
    // WHY the debt flag is asked and not the band: `PIN_FRONT_OWED` is the whole promise of the
    // grace (set by `arm_pin_to_the_front`, cleared by a no-file press). The band is the
    // setting's and answers no with `Always On Top` off — every pin this grace exists for — so
    // asking it ended the grace on its first tick and let the click's activation undo the raise
    // (pin behind the listing it was just raised over).
    if !PIN_FRONT_OWED.load(Ordering::SeqCst) {
        *owed = None;
        give_the_band_back(hwnd, foreground);
        return;
    }

    // Grace expired: nothing left to ask; the band is given back here rather than left to the
    // tick's own repair, which cannot know where the user is (see `give_the_band_back`).
    if now >= until {
        *owed = None;
        give_the_band_back(hwnd, where_the_band_goes_back(foreground, listing));
        return;
    }

    // Listing gone (folder closed inside the grace): the debt ends with it. `pin_stands_over` and
    // `the_pair_stands_over` return true for an invalid window, so the walk would never answer
    // for it; ending here also releases the band now rather than waiting for `until`, behind the
    // foreground when the user moved on (`give_the_band_back`).
    if !IsWindow(listing).as_bool() {
        *owed = None;
        give_the_band_back(hwnd, where_the_band_goes_back(foreground, listing));
        return;
    }

    // The band goes back on the press's clock, not on the foreground's word: Windows sets the
    // foreground before raising the window it names, so a release made on that answer could be
    // undone by the raise it was waiting for — Explorer over the pin, the flash this prevents
    // (see `PIN_BAND_HELD`).
    //
    // At that moment the user is in the listing the click activated: `HWND_NOTOPMOST` puts the
    // pin at the front of the ordinary band, over that listing (the band the press asked for and
    // the activation settle into one window over the picked file). Anywhere else — the user moved
    // to another program inside the grace — `give_the_band_back` lowers the pin behind the
    // foreground.
    //
    // Own-window pin at `band_until`: the band is released here, the debt is not dropped — the
    // `now >= until` return at the top of the function is the only place the debt ends. When the
    // desktop never applied the band (see `raise_pinned_preview`), `give_the_band_back` returns at
    // its own `!window_holds_the_topmost_band` check and the chase below re-raises without keeping
    // a band.
    if pin_is_its_own_window() && now >= band_until {
        give_the_band_back(hwnd, where_the_band_goes_back(foreground, listing));
        // Two clocks: `band_until` releases the band, `until` ends the debt. For a pick they are
        // the same moment; for an arrival hold (or an extended pick grace) `until` is the later
        // one, and what remains after the band goes is the chase below — a listing Explorer
        // activates after the band is gone would otherwise land over the pin (see
        // `A_PRESS_BAND_IS_HELD_FOR`).
    }

    if !unsafe { the_pair_stands_over(hwnd, listing) } {
        // Trace the chase: the pair's z-order state above the listing, read off the desktop (see
        // `pin_trace::what_is_above`).
        if pin_trace::wanted() {
            note_pin_trace!(
                "chase: pair under the listing above={} listing={}",
                pin_trace::what_is_above(hwnd),
                pin_trace::window_name(listing)
            );
        }
        raise_pinned_preview(hwnd, PIN_BAND_HELD.load(Ordering::SeqCst));
    }
}

/// Where the band a pick's press held goes back to: no window (front of the ordinary band) when
/// the foreground is the listing the click was made in, the pin itself, a previewed listing, or
/// the debt's listing is invalid; else the foreground window to go behind.
///
/// WHY one answer for the listing and the pin: the front of the band is where `HWND_NOTOPMOST`
/// leaves a window, and standing over the picked file while the user works in that listing is
/// the answer — releasing there is the pin staying where it was, not going behind what it
/// followed. Anywhere else the front of the band would be the pin over a program the user chose
/// (see `give_the_band_back` and `lower_pinned_preview`).
fn where_the_band_goes_back(foreground: HWND, listing: HWND) -> HWND {
    // A listing is not somewhere else to go: the recorded listing may be missing (`0`) or not the
    // foreground's frame, and reading "not the listing" as "the user moved on" lowered the pin
    // behind the very listing it was picked in and cleared the front it was owed. The keyboard
    // road has no press and never lowered; the mouse road must land in the same place — the
    // front of the band — while the user is still in a listing or in the pin (see
    // `keep_pin_at_the_front`).
    // Asked of the foreground's place, not the debt: a dialog is a listing only while
    // `a_listing_is_previewed` says so — with `Preview Settings → General → Enable in Browse Dialogs`
    // on the band stays in front of it, off it is another window and the band goes back (see
    // `src/app/seam.rs::a_listing_is_previewed`).
    let nowhere_else_to_go = listing.is_invalid()
        || foreground == listing
        || foreground == pinned_window()
        || crate::app::seam::a_listing_is_previewed(foreground);

    if nowhere_else_to_go {
        HWND::default()
    } else {
        foreground
    }
}

/// Give back the topmost band a pick's press held across the listing's activation, and leave the
/// pin where the user is.
///
/// CONTRACT: clears `PIN_BAND_HELD` first, always. When `PIN_FOLLOWING_BAND` is set the band is
/// kept (re-placed `HWND_TOPMOST`) and the function returns. Otherwise only an own-window pin
/// with `Always On Top` off that actually holds the topmost band is released; anything else is
/// left alone (no raise, no move).
///
/// WHY release here: a window in the topmost band is over every program, and with `Always On Top`
/// off that is what a pin must never be. The band is held only across a pick's click; every road
/// out of the grace releases it here rather than relying on the next placement (see
/// `raise_pinned_preview` and `keep_pin_at_the_front`).
///
/// ORDER: `HWND_NOTOPMOST` first, then `lower_pinned_preview(hwnd, behind)` when `behind` is a
/// real window that is not the pin, not the desktop, and not invalid — otherwise the front of the
/// ordinary band is where the pin stays. `HWND_NOTOPMOST` alone would put the pin at the front
/// of the ordinary band, over the program the user just moved to (see `lower_pinned_preview` and
/// `foreground_is_the_desktop`).
///
/// A window of this app's own is no exception, though the tick's demotion gate asks
/// `pid_is_the_previews` (`foreground_is_ours`) about the foreground: that gate keeps a pin from
/// being lowered behind its own film while the film is in front, but the band is released here
/// all the same — a band left held would stay over every program until the tick's band repair
/// (`src/ui/preview_window/event_loop.rs`).
///
/// `Move to Top` is not asked: a held band is over every program whatever the setting says, and
/// the setting being turned off is one more reason to release it. `Always On Top` pins keep
/// their band (the setting's). Where the pin lands after release is `lower_pinned_preview`'s
/// question.
///
/// `behind`: the window to go below, or 0 for the front of the band. Handed in rather than read
/// here (a test process cannot make its own window the foreground; only which window it is
/// matters).
unsafe fn give_the_band_back(hwnd: HWND, behind: HWND) {
    // ORDER: flag cleared first, whatever the band turns out to be: a hold that is over is over,
    // and every placement after this asks the setting again (see `PIN_BAND_HELD`).
    PIN_BAND_HELD.store(false, Ordering::SeqCst);

    // A band a press is still answering is not this road's to give back: the pin following the
    // listing owes the same front for the length of that press's answer; releasing it is the pin
    // the tooltip or the activation covers a tick before its own raise (see `PIN_FOLLOWING_BAND`).
    //
    // WHY the flag and not the rule it was decided by: a band taken for a listing belongs to the
    // press that took it and goes back on that press's clock, so this asks whether the hold still
    // stands. Asking whether the user is still in a listing re-took the band the tick had just
    // released and left the pin over the listing with `Always On Top` off (see
    // `settle_the_following_band`).
    if PIN_FOLLOWING_BAND.load(Ordering::SeqCst) {
        note_the_place(hwnd, "band kept: a press is still being answered for");
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST) };
        return;
    }

    if !pin_is_its_own_window() || pin_always_on_top() || !window_holds_the_topmost_band(hwnd) {
        return;
    }

    // ORDER: the band goes first, whatever follows: never leave a window in the topmost band with
    // no debt asking about it (see `PinFrontOwed`). It is the pair's band: the host owning the
    // chrome gives it back and Windows carries the chrome with the host (see
    // `pin_film_host::place_the_pin_in_the_band`).
    unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_NOTOPMOST) };

    if behind.is_invalid() || behind == hwnd || foreground_is_the_desktop(behind) {
        return;
    }

    lower_pinned_preview(hwnd, behind);
}

/// Whether the pin stands over `window` in the z-order right now: walking up via `GW_HWNDPREV`
/// from `window` reaches `hwnd`. Used by the pick grace (`keep_pin_at_the_front`) and tests.
///
/// CONTRACT: true when the pin is collapsed or `Move to Top` is off (nothing owed), and true for
/// an invalid `window` or `window == hwnd` (nothing to walk) — callers relying on false for a
/// dead listing must check `IsWindow` themselves (see `keep_pin_at_the_front`).
///
/// WHY read the desktop instead of remembering: another window's activation puts it in front,
/// and the pin's place is not this app's to record.
pub(super) unsafe fn pin_stands_over(hwnd: HWND, window: HWND) -> bool {
    if pin_is_collapsed() || !pin_update_move_to_top() {
        return true;
    }

    if window.is_invalid() || window == hwnd {
        return true;
    }

    let mut above = window;
    while !above.is_invalid() {
        if above == hwnd {
            return true;
        }

        above = GetWindow(above, GW_HWNDPREV).unwrap_or_default();
    }

    false
}

/// The front-most ordinary window a pin belongs behind: the first visible window in the z-order
/// that is not `except`, not this process or its current player (`foreground_is_ours`), not
/// topmost, and not the desktop (`Progman`/`WorkerW`, `foreground_is_the_desktop`).
///
/// CONTRACT: walks at most 200 windows; returns 0 (`HWND(null)`) when none matches.
/// WHY: a press in a topmost window (taskbar, tooltip, another app's band window) is no place to
/// lower behind — the pin would still stand over every ordinary window — so the front-most
/// ordinary window is the place the user is working in.
pub(super) unsafe fn front_ordinary_window(except: HWND) -> HWND {
    let mut window = GetTopWindow(HWND(ptr::null_mut())).unwrap_or_default();
    let mut seen = 0;
    while !window.is_invalid() && seen < 200 {
        if window != except
            && !foreground_is_ours(window)
            && IsWindowVisible(window).as_bool()
            && !window_holds_the_topmost_band(window)
            && !foreground_is_the_desktop(window)
        {
            return window;
        }

        window = GetWindow(window, GW_HWNDNEXT).unwrap_or_default();
        seen += 1;
    }

    HWND(ptr::null_mut())
}

/// Whether `window` belongs to this app: this process or the current player (`pid_is_the_previews`:
/// app pid or `VIDEO_PID`). Covers the pin, its menu, the engine page, the bubble and the
/// taskbar-button window.
///
/// CONTRACT: invalid `window` -> pid 0 -> false. A second player a step is replacing is not
/// covered (`a_window_of_ours` adds `engine_processes::holds_a_player`).
/// WHY: a pin that owes the front owes it to the listing; a foreground that is the app's own is
/// the app answering itself (a menu, a press on the pin's caption), not the user leaving the
/// listing.
pub(super) unsafe fn foreground_is_ours(window: HWND) -> bool {
    let mut pid = 0u32;
    GetWindowThreadProcessId(window, Some(&mut pid));
    pid_is_the_previews(pid)
}

/// Whether `window` is a window of this app's own: this process, the current player, or any
/// recorded player (`engine_processes::holds_a_player`), including a second player a step is
/// replacing.
///
/// CONTRACT: invalid window -> false.
/// WHY wider than `foreground_is_ours` (`pid_is_the_previews`): a step has two players alive at
/// once, and the outgoing one is exactly the wrong answer where a keyboard is about to be handed
/// to a window — it is killed by the close doing the hand-back. Callers: `a_hand_back_goes_to`,
/// `src/ui/preview_window/pin_window.rs::give_back_a_foreground_that_is_ours`, the out-of-focus
/// close check (`src/ui/preview_window/event_loop.rs`), and the launch trace
/// (`note_the_foreground_before_a_player`).
pub(super) fn a_window_of_ours(window: HWND) -> bool {
    if window.is_invalid() {
        return false;
    }

    let mut pid = 0u32;
    unsafe { GetWindowThreadProcessId(window, Some(&mut pid)) };
    pid_is_the_previews(pid) || crate::app::engine_processes::holds_a_player(pid)
}

/// The window in front when the last player was begun, and when: where a player's own window
/// hands the foreground back to when it has taken it (see `give_the_foreground_back_from`).
///
/// WHY the moment travels with the window: the monitor keeps styling the player's window for as
/// long as the film plays, and a front that window takes long after the launch is not the
/// activation this record is for — handing it back then would undo whatever the user did since
/// (see `a_front_request_is_young_enough`).
static FOREGROUND_BEFORE_A_PLAYER: Mutex<Option<(isize, Instant)>> = Mutex::new(None);

/// Remember the window in front before a player is begun, and trace it: a window this app
/// begins is never the window the user is in.
///
/// WHY before the spawn: the player's window is created activated and only styled afterwards
/// (`WS_EX_NOACTIVATE` via `apply_noactivate_to_hwnd` or the eager
/// `style_the_window_before_the_show` pass in `src/ui/preview_window/ffplay_window.rs`), so the
/// launch takes the keyboard from whatever had it. Read at the give-back instead, the recorded
/// window would already be behind the player's own.
///
/// The trace line records the window and `a_window_of_ours` so a run can tell whether the
/// hand-back target came off the pin or off the listing; the give-back's own line
/// (`foreground given back ...`, `give_the_foreground_back_from`) is read beside it (see
/// `a_hand_back_goes_to`).
pub(super) fn note_the_foreground_before_a_player() {
    let front = unsafe { GetForegroundWindow() };
    if let Ok(mut before) = FOREGROUND_BEFORE_A_PLAYER.lock() {
        *before = Some((front.0 as isize, Instant::now()));
    }
    note_pin_trace!(
        "foreground before a player {:?} ours {}",
        front,
        a_window_of_ours(front) as u8,
    );
}

/// Where the foreground goes when a player this app began holds it: `None` unless
/// `front == player` (and `player` valid); else `Some(behind)` where `behind` is
/// `a_foreground_to_give_back(before.0, player)`, only when valid and not `player`.
///
/// WHY a player window holding the foreground matters: the keyboard hook compares the foreground
/// against the pin's published handles (`src/shell/key_input.rs::pin_owns_caret`), so while the
/// player holds it a standing pin answers every `Space` on the machine — and a pin that is not
/// `Always On Top` claims a keyboard nobody offered it.
pub(super) fn a_players_foreground_goes_to(
    front: HWND,
    player: HWND,
    before: (isize, Instant),
) -> Option<HWND> {
    if player.is_invalid() || front != player {
        return None;
    }

    let behind = a_foreground_to_give_back(before.0, player.0 as isize);
    let behind = HWND(behind as *mut _);
    (!behind.is_invalid() && behind != player).then_some(behind)
}

/// Whether a hand-back is still the launch's to make, for the band the player belongs to:
/// `!pinned || a_front_request_is_young_enough(before.1, now)`.
///
/// WHY the bound is the pin's only: a pin is the window the user is working in, so a front it
/// asks for long after the launch is undoing a click the user made since (see
/// `a_front_request_is_young_enough`). A hover is put up under the pointer and taken down by it,
/// nothing of the user's is in front of it, and its player's front is given back however long
/// the player took to appear.
pub(super) fn the_hand_back_is_still_wanted(
    pinned: bool,
    before: (isize, Instant),
    now: Instant,
) -> bool {
    !pinned || a_front_request_is_young_enough(before.1, now)
}

/// The window the last player was begun in front of, and when; `None` where no player has been
/// begun yet (see `FOREGROUND_BEFORE_A_PLAYER`).
fn the_foreground_before_a_player() -> Option<(isize, Instant)> {
    FOREGROUND_BEFORE_A_PLAYER
        .lock()
        .ok()
        .and_then(|before| *before)
}

/// Where a player's window hands the foreground back: the recorded window while it still exists
/// and is not a player (`engine_processes::holds_a_player` false), else
/// `front_ordinary_window(player)` (0 when none).
/// CONTRACT: `recorded` invalid/gone or held by a recorded player -> the visible, non-topmost,
/// non-ours, non-desktop window behind `player`.
///
/// WHY a window of this app's own is allowed here: a step begins a player while the user is in the
/// pin, and the window recorded before the launch is the pin's own — giving the keyboard back
/// there keeps an arrow walking the pin's folder after a step. A *player* window is rejected: the
/// outgoing film, which the launch found in front because it had taken the foreground itself and
/// which a hand-over may be ending (cf. `the_window_behind` for the keyboard hand-back's variant).
fn a_foreground_to_give_back(recorded: isize, player: isize) -> isize {
    let recorded = HWND(recorded as *mut _);
    let a_player = |window: HWND| {
        let mut pid = 0u32;
        unsafe { GetWindowThreadProcessId(window, Some(&mut pid)) };
        crate::app::engine_processes::holds_a_player(pid)
    };

    if !recorded.is_invalid() && unsafe { IsWindow(recorded).as_bool() } && !a_player(recorded) {
        return recorded.0 as isize;
    }

    unsafe { front_ordinary_window(HWND(player as *mut _)) }.0 as isize
}

/// Give the foreground back where a player window this app began holds it (`front == player`),
/// asking for `a_hand_back_goes_to(taken_from, a_pin_that_stands())`.
///
/// WHY the retry: a refused `SetForegroundWindow` leaves the front on the player's window, which
/// this app has just made invisible — no visible window is active, Explorer paints no caption,
/// Chrome stops painting its UI until clicked. When the first ask was redirected to the pin
/// (`owed != taken_from`) and refused, ask again for `taken_from` (see `a_hand_back_goes_to`).
/// SAFETY: `player` is a window this app began; the window handed the foreground is read from the
/// desktop, not held by the caller.
pub(super) unsafe fn give_the_foreground_back_from(player: HWND) {
    let front = GetForegroundWindow();

    // A stale request is one nothing is coming for: a player's window is styled for as long as its
    // film plays, so this runs long after the launch that armed it (only the pin band is bounded;
    // see `the_hand_back_is_still_wanted`). No recorded launch -> nothing to give back.
    let Some(before) = the_foreground_before_a_player() else {
        return;
    };
    if front == player && !the_hand_back_is_still_wanted(pinned(), before, Instant::now()) {
        note_pin_trace!(
            "foreground left where it is: the launch that asked for it is {}ms old",
            before.1.elapsed().as_millis(),
        );
        return;
    }

    if let Some(taken_from) = a_players_foreground_goes_to(front, player, before) {
        let owed = a_hand_back_goes_to(taken_from, a_pin_that_stands());
        let mut behind = owed;
        let mut granted = unsafe { SetForegroundWindow(behind) }.as_bool();
        if !granted && owed != taken_from {
            // A front this app may not take for the pin is still owed to the window it came from
            // (`taken_from`, the recorded window); never leave it on the window the app has just
            // made invisible (see the note over this function).
            behind = taken_from;
            granted = unsafe { SetForegroundWindow(taken_from) }.as_bool();
        }
        // One trace line per real hand-back (only inside the `Some`): player, window asked for,
        // granted, front before/after — which window let e.g. a `Space` pin-out-of-listing happen.
        let after = unsafe { GetForegroundWindow() };
        note_pin_trace!(
            "foreground given back {:?} -> {:?} granted={} front_before={:?} front_after={:?}",
            player,
            behind,
            granted as u8,
            front,
            after,
        );
    }
}

/// The pin's own window when one stands and is not collapsed — the window a step's hand-back
/// prefers (`a_hand_back_goes_to`).
/// `pinned() && !pin_is_collapsed()` && `pin_real_window::real_pin_window()`; `None` for a pin
/// drawn in the preview window (audio, pictures, text), a hover, a collapsed bubble, or no pin.
pub(super) fn a_pin_that_stands() -> Option<HWND> {
    (pinned() && !pin_is_collapsed())
        .then(pin_real_window::real_pin_window)
        .flatten()
}

/// The window a player's hand-back goes to, by the window the front was taken from (`taken_from`)
/// and the standing pin (`the_pin` = `a_pin_that_stands()`).
///
/// CONTRACT: a foreign `taken_from` (`!invalid && !a_window_of_ours`) gets itself back — it is the
/// window the user's last click made active; a window of ours (`a_window_of_ours`: app process or
/// any recorded player) goes to `the_pin`, else stays `taken_from`.
/// WHY: a step made in the pin records the pin (or the player it replaced) as `taken_from`; the
/// hand-back must land on the pin so an arrow walk of the pin's folder keeps working. Handing a
/// foreign window's front to the pin asks from a process not in front and is often refused, which
/// leaves the front on the player's invisible window (see `give_the_foreground_back_from`).
pub(super) fn a_hand_back_goes_to(taken_from: HWND, the_pin: Option<HWND>) -> HWND {
    if !taken_from.is_invalid() && !a_window_of_ours(taken_from) {
        return taken_from;
    }

    the_pin.unwrap_or(taken_from)
}

/// The window a keyboard belongs to when one of ours holds it: `recorded` while it is valid, not
/// `ours`, not a window of ours (`a_window_of_ours`), and still exists (`IsWindow`), else
/// `front_ordinary_window(ours)`. CONTRACT: 0 when that finds no ordinary window.
///
/// WHY windows of ours are rejected: the pin records where its keyboard came from at take-up
/// (`PinKeyboard { behind }`) and hands it back at close, and a step begins a player between the
/// two — a recorded player/preview window is one the close is about to kill, so
/// `SetForegroundWindow` is refused and the foreground stays on a window of ours (publishes no
/// pin, answers no pointer, hovers nothing until the user clicks the listing).
pub(super) fn the_window_behind(recorded: isize, ours: isize) -> isize {
    let recorded = HWND(recorded as *mut _);
    if !recorded.is_invalid()
        && recorded.0 as isize != ours
        && !a_window_of_ours(recorded)
        && unsafe { IsWindow(recorded).as_bool() }
    {
        return recorded.0 as isize;
    }

    let behind = unsafe { front_ordinary_window(HWND(ours as *mut _)) };
    if behind.is_invalid() {
        0
    } else {
        behind.0 as isize
    }
}

/// Whether `pid` is this app's own process or the one player it currently runs (`VIDEO_PID`:
/// ffplay/mpv/f3d/audio; one player record per viewer).
///
/// A player's window is not a program the user is working in: read as one, the tick lowers a pin
/// behind its own film when that window comes to the front (the picture left over the band), and
/// a picking press whose new film's window lands before the raise follows the same road.
/// `foreground_is_ours` asks this for the watch/demotion; `a_window_of_ours` adds
/// `engine_processes::holds_a_player` for the second player a step may be replacing.
pub(super) fn pid_is_the_previews(pid: u32) -> bool {
    pid != 0 && (pid == unsafe { GetCurrentProcessId() } || pid == VIDEO_PID.load(Ordering::SeqCst))
}

/// Whether `window` is the desktop shell: class `Progman` (a press on the wallpaper) or `WorkerW`
/// (an animated wallpaper host). Desktop icons are a listing this app previews (see
/// `src/shell/explorer_hook/desktop.rs`), and the desktop is the bottom of the z-order — never a
/// window to lower a pin behind.
///
/// A press on the desktop names no file, so the pin gives the front back (`lower_pinned_preview`)
/// but keeps its place: the band is given back and the pin stays where it stands, as an ordinary
/// window no other window was pressed over keeps its place.
pub(super) unsafe fn foreground_is_the_desktop(window: HWND) -> bool {
    let mut name = [0u16; 32];
    let len = GetClassNameW(window, &mut name).max(0) as usize;
    let class = String::from_utf16_lossy(&name[..len.min(name.len())]);
    class == "Progman" || class == "WorkerW"
}

/// The box a pinned document's viewer is given: `content` (screen px) inset by
/// `logical_px(dpi, PIN_DOCUMENT_MARGIN_PIXELS).max(1)` screen px on every side, width/height
/// clamped to >= 1 (`engines::webview_preview::Area`, screen px).
///
/// The margin is what keeps the pin a pin around a document: the viewer covers neither the
/// window's edges (a press there is still an edge press) nor the caption above; the pin paints
/// the band and the margin is the frame seen of it (see `render_pinned_preview_at`).
pub(super) fn the_documents_area(
    content: ScreenRegion,
    dpi: u32,
) -> crate::engines::webview_preview::Area {
    let margin = logical_px(dpi, PIN_DOCUMENT_MARGIN_PIXELS).max(1);

    crate::engines::webview_preview::Area {
        x: content.0 + margin,
        y: content.1 + margin,
        width: (content.2 - content.0 - 2 * margin).max(1),
        height: (content.3 - content.1 - 2 * margin).max(1),
    }
}

/// Whether this pin is owed the Chromium PDF viewer in its band. CONTRACT: pin up and not
/// collapsed (`pinned_content().is_some()`), `the_pinned_document_is_full()` (the pin's own mode,
/// not the setting) and `CURRENT_MEDIA` is `MediaType::Pdf`.
///
/// Gates `open_the_pins_pdf_viewer` and the PDF half of `place_pinned_siblings`; when false a
/// pinned document is the single page a hover of the same file is (static raster), and any viewer
/// the pin holds is closed by `place_pinned_siblings`' else branch
/// (`engines::pdf_viewer::close_the_pin`).
pub(super) fn the_bands_pdf_viewer_is_owed() -> bool {
    pinned_content().is_some()
        && the_pinned_document_is_full()
        && CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| media.as_ref().map(|media| media.media_type))
            == Some(MediaType::Pdf)
}

/// Whether the pin's band is a PDF file regardless of mode: pin up and not collapsed
/// (`pinned_content().is_some()`) and `CURRENT_MEDIA` is `MediaType::Pdf`. `place_pinned_siblings`
/// asks it to close a viewer when `the_bands_pdf_viewer_is_owed()` went false.
fn the_band_is_a_pdfs() -> bool {
    pinned_content().is_some()
        && CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| media.as_ref().map(|media| media.media_type))
            == Some(MediaType::Pdf)
}

/// Hand a pinned PDF's band to Chromium's viewer (`engines::pdf_viewer::open`): owner =
/// `pinned_window()`, box = `the_documents_area(content, dpi)`, mode = `the_pinned_document_is_full()`.
/// No-op unless `kind == Some(MediaType::Pdf)` and the pin has a window; called only from
/// `place_pinned_siblings` under `the_bands_pdf_viewer_is_owed()`. Until the document arrives (and
/// where it never does) the band shows the static raster the pin already holds.
pub(super) fn open_the_pins_pdf_viewer(
    kind: Option<MediaType>,
    path: &Path,
    content: ScreenRegion,
    dpi: u32,
) {
    if kind != Some(MediaType::Pdf) {
        return;
    }

    let window = pinned_window();

    if window.is_invalid() {
        return;
    }

    crate::engines::pdf_viewer::open(
        path,
        window.0 as isize,
        the_documents_area(content, dpi),
        the_pinned_document_is_full(),
    );
}

/// Whether this pin's band and its PDF viewer (or owed viewer) disagree — the tick's repair
/// question (`engines::pdf_viewer::a_placement_is_owed`). False unless `CURRENT_MEDIA` is
/// `MediaType::Pdf`, `pinned_content()` answers and `pinned_window()` is valid; box =
/// `the_documents_area(content, dpi_at(content.0, content.1))`; mode = the pin's own
/// `the_pinned_document_is_full()`.
///
/// Both directions of the pin's mode: a false mode answers `a_placement_is_owed(.., false)` — true
/// while a viewer is owed/up/arriving, which sends the tick to `place_pinned_siblings` to close it;
/// a true mode asks for a placement (move if up, open if owed). The setting is read only at a
/// take-up, never under a standing pin.
///
/// WHY the tick asks: a re-boxing road moves the pin window and publishes the viewer's box in a
/// second call into the viewer thread (a round trip that may be mid-navigation), so a lost
/// placement leaves the viewer beside its pin until the next hand-driven box change. Reads only the
/// band, the published viewer state and the pin's mode; a tick that agrees is cheap.
pub(super) fn the_pins_document_is_not_where_it_belongs() -> bool {
    // Kind first: one CURRENT_MEDIA lock for any pin that is not a PDF and has no document to place.
    let kind = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type));

    if kind != Some(MediaType::Pdf) {
        return false;
    }

    let Some(content) = pinned_content() else {
        return false;
    };

    let owner = pinned_window();

    if owner.is_invalid() {
        return false;
    }

    let area = the_documents_area(content, dpi_at(content.0, content.1));

    crate::engines::pdf_viewer::a_placement_is_owed(
        owner.0 as isize,
        area,
        the_pinned_document_is_full(),
    )
}

/// Place what stands in the pinned window's band: the PDF viewer (`open_the_pins_pdf_viewer` /
/// `pdf_viewer::place`), the film/model sibling (`ensure_pinned_sibling_box`), the engine page
/// (`webview_preview::raise`) and the Shell's page thumbnail (`pin_page_thumbnail::the_page_was_placed`).
/// The band is the hole the pinned window leaves, so the picture is theirs and the caption this
/// app's (see `render_pinned_preview_at`).
///
/// Called on every box change (take-up, swap, walk step, maximize, restore, drag, resize, display
/// change, band setting) and from the tick only when owed (`the_pin_owes_a_show`,
/// `engines::pdf_viewer::is_arriving_for`, `the_pins_document_is_not_where_it_belongs`,
/// `pin_page_thumbnail::the_band_is_owed_a_page`).
pub(super) fn place_pinned_siblings() {
    let Some(content) = pinned_content() else {
        return;
    };

    // PDF viewer: this road places it on every take-up/swap/walk/maximize/display change;
    // `pdf_viewer::open` keeps one ask per (file, owner), box = band less the document margin
    // (`the_documents_area`), mode = `the_pinned_document_is_full()`.
    let document_dpi = dpi_at(content.0, content.1);

    // Any viewer owed/up/arriving for this pin after the band stopped being a full-mode PDF is a
    // stray (e.g. a swap's `take_down_pinned_media` did not run); asked once before the branches
    // so the else close below is one road.
    let pin_window = pinned_window();
    let stray_viewer = !pin_window.is_invalid()
        && crate::engines::pdf_viewer::a_placement_is_owed(
            pin_window.0 as isize,
            the_documents_area(content, document_dpi),
            false,
        );

    if the_bands_pdf_viewer_is_owed() {
        if let Some((path, _)) = pinned_media_owner() {
            open_the_pins_pdf_viewer(Some(MediaType::Pdf), &path, content, document_dpi);
        }
    } else if the_band_is_a_pdfs() || stray_viewer {
        // The band is no longer a full-mode PDF (mode switched to page, or media moved to another
        // kind): `pdf_viewer::close_the_pin` drains this pin's asks and closes the viewer's
        // controller/HWND; the WebView2 environment stays warm and the viewer thread publishes
        // the change that repaints the band (`engines::pdf_viewer::close_the_pin`).
        let pin = pinned_window();

        if !pin.is_invalid() {
            crate::engines::pdf_viewer::close_the_pin(pin.0 as isize);
        }
    }

    // Owner key = the pin's own window: `pdf_viewer::place` is per-owner and a no-op unless a
    // viewer is owed for it.
    let owner = pinned_window();
    if !owner.is_invalid() {
        crate::engines::pdf_viewer::place(
            owner.0 as isize,
            the_documents_area(content, document_dpi),
        );
    }

    let kind = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type));
    // Read once and reused for both the raise and the thumbnail registration, so the window
    // `webview_preview::raise` moves and the band `the_page_was_placed` points at are one
    // `(path, content)` of the same pin.
    let page = engine_page_in_the_band();

    match kind {
        // Model: a picture in the host window (the box the Shell stretches f3d's window into) —
        // same placement as a film; without it a hand carrying the pin leaves the picture behind
        // (see `f3d_player`).
        Some(MediaType::Video) | Some(MediaType::Model) => ensure_pinned_sibling_box(content),
        // Engine page (SVG/font): a window of somebody else's standing in the band; `raise` puts
        // it back at the band and re-asks for it (a move, not a navigation) — the pin may just
        // have been raised over the window covering the page too (`webview_preview::raise`).
        // Where `Host::put_window` puts it: a running page in front of the pin; a drawn page as an
        // invisible click-through source at the bottom of the z-order, shown through the Shell
        // thumbnail (`pin_page_thumbnail`).
        Some(MediaType::EngineSvg) | Some(MediaType::EngineFont) => {
            if let Some((path, content)) = page.as_ref() {
                webview_preview::raise(
                    path,
                    webview_preview::Area {
                        x: content.0,
                        y: content.1,
                        width: (content.2 - content.0).max(1),
                        height: (content.3 - content.1).max(1),
                    },
                    engine_background(path),
                );
            }
        }
        _ => {}
    }

    // Re-point the Shell thumbnail at the same band (`the_page_was_placed` is a rectangle's work:
    // destination = band in pin client px, source = the page's whole client; the page window was
    // placed above). A drag step with the band unchanged costs nothing here (`pin_page_thumbnail`).
    pin_page_thumbnail::the_page_was_placed(page.map(|(_, content)| content));
}

/// The engine-drawn page a pin of its own is framing and its band: `Some((path, content))` iff
/// `pin_is_its_own_window()`, `CURRENT_MEDIA` is `EngineSvg | EngineFont` (SVG, font specimen, or
/// the HTML page handed as `EngineSvg`; see `engine_svg_media`), and `pinned_content()` /
/// `pinned_media_owner()` both answer (pin up and not collapsed). `None` for every other kind.
///
/// Whether that page stands in front of the pin or is its thumbnail source is
/// `a_running_page_holds_the_band`'s answer, not this one's (see `pin_page_thumbnail`).
pub(super) fn engine_page_in_the_band() -> Option<(PathBuf, ScreenRegion)> {
    if !pin_is_its_own_window() {
        return None;
    }
    let kind = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type));
    if !matches!(
        kind,
        Some(MediaType::EngineSvg) | Some(MediaType::EngineFont)
    ) {
        return None;
    }
    let content = pinned_content()?;
    let (path, _) = pinned_media_owner()?;
    Some((path, content))
}

/// Whether the page in the pin's band stands in front of the pin: a running page
/// (`webview_preview::the_shown_page_runs`) is the user's to click, so its window keeps the band
/// above the pin's and a press on the band never reaches the pin — the one thing a pin of a page
/// owes that other pins do not (see `put_pin_at_the_front`).
///
/// Every other page is the pin's picture: an invisible click-through source at the bottom of the
/// order drawn via the Shell thumbnail (see `pin_page_thumbnail`), so a press on it is the pin's
/// own and raises the pin like any other kind.
pub(super) fn a_running_page_holds_the_band() -> bool {
    engine_page_in_the_band().is_some() && webview_preview::the_shown_page_runs()
}

/// Whether the engine page a pin of an engine kind stands on is on screen — the gate before
/// anything of such a pin is raised (see `show_pinned_window`).
///
/// CONTRACT: `true` when no pin is up or the pin's kind is not `is_engine()`; else
/// `webview_preview::is_showing() && webview_preview::showing_path() == pinned_path()`.
/// WHY: the engine publishes `showing_path` only once the page has presented; a pin raised on a
/// source that has presented nothing is a band the Shell fills with that window's default icon
/// (its class's application pictogram). The preview loop's hover reveal gates on the same
/// `showing_path` match (`src/ui/preview_window/event_loop.rs`).
pub(super) fn the_pins_page_is_on_the_screen() -> bool {
    if !pinned() || !current_media_type().is_some_and(|kind| kind.is_engine()) {
        return true;
    }

    webview_preview::is_showing() && webview_preview::showing_path() == pinned_path()
}

/// The media box (`ScreenRegion`, screen px) of a pin that is up and not collapsed; `None` with
/// no pin or a collapsed one (a collapsed pin has no band for anybody else's window to stand in).
pub(super) fn pinned_content() -> Option<ScreenRegion> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    (!pin.collapsed).then_some(pin.content)
}

/// The sound card's controls (`CardChrome`) as they stand, snapshotted before `CURRENT_MEDIA` is
/// held and handed to `MediaData::refresh_audio_card`; `None` with no pin or a collapsed pin.
///
/// ORDER: pin lock -> `CURRENT_MEDIA` (`pin_playback::toggle_pinned_playback` takes them that
/// way); `refresh_audio_card`/`relayout_audio_card` run with `CURRENT_MEDIA` held (see
/// `audio_engine::audio_card`), so the pin must be read here and passed in, never under that lock.
///
/// `paused` is the loop's own record of a held player of this app's (FFmpeg); the engine's own
/// hold is asked here (`video_player::is_paused()`; see `a_sound_that_is_held`). For an FFmpeg
/// sound the play glyph also reads the live player (`pin_playback::a_sound_is_playing`), so a card
/// with no player behind it (between passes, or a player that was killed) shows the play glyph.
pub(super) fn pinned_audio_chrome(paused: Option<f64>) -> Option<CardChrome> {
    // Published flag (`pin_is_up_here`) first: asked on every tick's full media look, and a run
    // with nothing pinned pays one atomic load.
    if !pinned() {
        return None;
    }

    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    // A collapsed pin has no card on screen, and a card with no window to press has no controls —
    // the `Card.controls == None` answer a hover card gives (`src/text/audio_preview/card.rs`).
    if pin.collapsed {
        return None;
    }

    // Play glyph: playing unless a sound card shows and `a_sound_that_is_held` says it is held —
    // the engine's own `video_player::is_paused()` for a Native player, or `paused` for an FFmpeg
    // player this app ended to hold. Asked only when a card shows (else true). For an FFmpeg sound
    // the card additionally reads the live player (`pin_playback::a_sound_is_playing` —
    // `CURRENT_MEDIA.video_process`), so a sound between passes (`End of File = Jump/Pause` peeled
    // the exited player off; next file not landed yet) shows the play glyph and drops to the
    // resting repaint cadence instead of claiming a player that is gone (30 fps repaint forever).
    let playing = if pin_shows_an_audio_card(pin) {
        let player = audio_track::playable(&pin.path)
            .map_or(Player::Ffmpeg, |track| playing_player(&pin.path, &track));

        match player {
            Player::Native => {
                video_player::is_playing()
                    && !a_sound_that_is_held(paused, player, video_player::is_paused())
            }
            Player::Ffmpeg => paused.is_none() && pin_playback::a_sound_is_playing(),
        }
    } else {
        true
    };

    Some(CardChrome {
        playing,
        volume: pin.volume.level,
        always_on_top: pin_always_on_top(),
        // A card drawn in this process's window says what became of the window: a pin, or a
        // window handed off to its own process (see `app::detach`).
        detached: crate::app::detach::is_detached(),
        hovered: pin.audio_hovered,
        pressed: pin.audio_pressed,
        window_buttons: pin.audio_window_buttons,
    })
}

/// Whether `pin` is showing a sound's card: `!pin.collapsed && !pin.transport_bar && !pin.overlay
/// && pin.frame == PinFrame::None` — the four pin fields every sound-card question is gated on.
///
/// WHY pin fields, not `CURRENT_MEDIA`'s kind: window procedures may ask this while the media lock
/// is held (see `MediaData::refresh_audio_card`), and all four are settled at take-up from the kind.
/// A sound is the only kind with no transport strip, no overlay chrome and no resizable frame.
pub(super) fn pin_shows_an_audio_card(pin: &PinnedPreview) -> bool {
    !pin.collapsed && !pin.transport_bar && !pin.overlay && pin.frame == PinFrame::None
}

/// The box a pin of a sound is given: its hover's top-left corner (`rect.0`, `rect.1`) with the
/// width/height `audio_preview::measure` returns for the pinned card (controls chrome, clock 0,
/// `audio_options_of(scale)`), measured in `audio_box_room(work_area_at(rect.0, rect.1), scale, dpi)`.
/// `scale` is the pin's remembered share (`PinnedPreview::audio_scale`, the hover frame's share,
/// falling back to `current_audio_scale()` in `pin_install`), so an Audio Scaling change under the
/// hover does not resize the pinning window.
///
/// CONTRACT: returns `rect` unchanged when `audio_card` or `measure` is `None`. The pinned card
/// carries the control row where a hover's has none — the row sits in the bar's line, carved out
/// of the bar's width rather than growing the hover card's height
/// (`src/text/audio_preview/page.rs::bar_row`) — so the pin is re-measured at the same room the
/// hover was (`audio_box_room`); the take-up's clamp afterwards pulls a box the card cannot fit
/// back onto the display. A sound has no caption (`pinned_caption_height` returns 0).
pub(super) fn pinned_audio_card_box(
    rect: ScreenRegion,
    path: &Path,
    dpi: u32,
    scale: PreviewScale,
) -> ScreenRegion {
    let chrome = Some(CardChrome {
        playing: false,
        volume: current_audio_volume(),
        always_on_top: pin_always_on_top(),
        // A box measured for a pin about to stand: no mark's ink is part of a card's layout, so
        // neither the detach button's state nor the play glyph is asked (`playing: false`).
        detached: false,
        hovered: None,
        pressed: None,
        window_buttons: false,
    });
    let Some(card) = audio_card(path, None, None, 0, 0, chrome) else {
        return rect;
    };

    let room = audio_box_room(work_area_at(rect.0, rect.1), scale, dpi);
    let Some((width, height)) = audio_preview::measure(
        &card,
        room.width.max(1),
        room.height.max(1),
        dpi,
        audio_options_of(scale),
    ) else {
        return rect;
    };

    (
        rect.0,
        rect.1,
        rect.0 + width as i32,
        rect.1 + height as i32,
    )
}

/// Options a pinned sound's card is drawn with: `audio_options_of(share)` from the pin's
/// remembered `PinnedPreview::audio_scale` (theme/mark offset still read live), else
/// `current_audio_options()` for a pin that remembers none (no sound card).
/// CONTRACT: hit tests (press, seek, volume popup geometry, window-button band) use this, never
/// the live config, so a press matches the layout the card is drawn in; an Audio Scaling change
/// reaches the next take-up only.
pub(super) fn pinned_audio_options(pin: &PinnedPreview) -> AudioPreviewOptions {
    pin.audio_scale
        .map(audio_options_of)
        .unwrap_or_else(current_audio_options)
}

/// The card control under window point `(x, y)`, or `None` when no sound card shows
/// (`pin_shows_an_audio_card`). UNIT: card coords = window `y` less `pinned_media_band_rows(pin).0`
/// (0 for a sound card: no caption/transport); card x/width = `pin.content` width; dpi/options =
/// `pin.dpi` / `pinned_audio_options(pin)`. Same transform as `window_proc::media_point`.
pub(super) fn pin_audio_control_at(pin: &PinnedPreview, x: i32, y: i32) -> Option<CardControl> {
    if !pin_shows_an_audio_card(pin) {
        return None;
    }

    let (top, _) = pinned_media_band_rows(pin);

    audio_preview::control_at(
        x,
        y - top,
        (pin.content.2 - pin.content.0).max(1) as u32,
        pin.dpi,
        pinned_audio_options(pin),
        true,
    )
}

/// Every card control's hit box in screen coordinates (`None` unless a sound card shows):
/// `audio_preview::control_hit_boxes` at the pin's width/dpi/options, offset by the media band
/// top row and the window's `(left, top)` (the card fills the pin's media box; x is not offset).
///
/// Published for the Explorer hook only (`src/ui/preview_window.rs::publish_pin_button_boxes` ->
/// `app::seam::pin_button_covers`, `src/shell/explorer_hook/pin_watch.rs`); the window procedure
/// hit-tests presses itself with `audio_preview::control_at` (`pin_audio_control_at`), so both
/// must be laid out with the same options/width/dpi (see `audio_preview::control_hit_boxes`).
pub(super) fn pin_audio_control_rects(
    pin: &PinnedPreview,
) -> [Option<ScreenRegion>; audio_preview::CARD_CONTROL_BOXES] {
    let mut boxes = [None; audio_preview::CARD_CONTROL_BOXES];
    if !pin_shows_an_audio_card(pin) {
        return boxes;
    }

    let (band_top, _) = pinned_media_band_rows(pin);
    let (window_left, window_top, _, _) = pin.window_box();
    let width = (pin.content.2 - pin.content.0).max(1) as u32;

    for (slot, control) in boxes.iter_mut().zip(audio_preview::control_hit_boxes(
        width,
        pin.dpi,
        pinned_audio_options(pin),
    )) {
        *slot = control.map(|rect| {
            (
                window_left + rect.left,
                window_top + band_top + rect.top,
                window_left + rect.right,
                window_top + band_top + rect.bottom,
            )
        });
    }

    boxes
}

/// Whether window point `(x, y)` lies on the facts line of the pin's sound card — the input to
/// `pin.audio_facts_hovered`, which `audio_facts_line_engaged` turns into `NameScroll::set_engaged`.
///
/// `pin.audio_facts_rect` is stored in card px at take-up (`note_audio_facts_rect`); `y` is taken
/// to card coords by subtracting `pinned_media_band_rows(pin).0` (= 0 for a sound card), as in
/// `pin_audio_control_at`. `false` when no row was stored (non-audio pin, or no track).
pub(super) fn pin_audio_facts_at(pin: &PinnedPreview, x: i32, y: i32) -> bool {
    let Some((left, top, right, bottom)) = pin.audio_facts_rect else {
        return false;
    };

    let (band_top, _) = pinned_media_band_rows(pin);
    let y = y - band_top;

    x >= left && x < right && y >= top && y < bottom
}

/// Store the sound card's facts-line row (card px) in `pin.audio_facts_rect`, computed by
/// `audio_engine::audio_facts_rect` at the moment the card clock is in hand: the
/// `src/ui/preview_window/event_loop.rs::PreviewMessage::Pin` arm's Audio branch (both a first pin
/// take-up and the take-up every install ends on).
pub(super) fn note_audio_facts_rect(
    path: &Path,
    elapsed: Option<f64>,
    duration: Option<f64>,
    width: u32,
    dpi: u32,
) {
    let row = audio_facts_rect(path, elapsed, duration, width, dpi)
        .map(|rect| (rect.left, rect.top, rect.right, rect.bottom));

    if let Some(mut state) = pin_state() {
        if let Some(pin) = state.pin_mut() {
            pin.audio_facts_rect = row;
        }
    }
}

/// Whether the facts line of the on-screen card is to travel (`NameScroll::set_engaged`): `true`
/// when no pin is up (a hover's line always travels), else `pin.audio_facts_hovered`, set from
/// `pin_audio_facts_at` on moves and on the tick; `true` if pin state cannot be read.
pub(super) fn audio_facts_line_engaged() -> bool {
    if !pinned() {
        return true;
    }

    pin_state()
        .and_then(|state| state.pin().map(|pin| pin.audio_facts_hovered))
        .unwrap_or(true)
}

/// Whether window point `(x, y)` is in the reveal region of the card's four window buttons
/// (AlwaysOnTop, Detach, Minimize, Close): both axes must hold —
/// `y < audio_preview::window_button_band` and `left <= x < right` from
/// `audio_preview::window_button_span` (leftmost/rightmost button plus the hand margin). The band
/// alone spans the whole window width, so either axis alone accepts too much of the card.
///
/// `(x, y)` are window-local, which for a sound card are card-local coordinates (no caption or
/// transport; a playlist band below the card is outside this test). GOTCHA: a failed layout
/// returns band 0 / span `(0, 0)`, disabling the buttons.
pub(super) fn pin_audio_window_buttons_at(pin: &PinnedPreview, x: i32, y: i32) -> bool {
    if y >= audio_preview::window_button_band(pin.dpi, pinned_audio_options(pin)) {
        return false;
    }

    let width = (pin.content.2 - pin.content.0).max(1);
    let (left, right) =
        audio_preview::window_button_span(pin.dpi, pinned_audio_options(pin), width);

    x >= left && x < right
}

/// Reveal margin above and below the card's command bar, in logical px (scaled by
/// `logical_px(dpi, ...)` in `pin_audio_command_bar_band`): a hand aiming at the controls stands a
/// little outside the tight bar row (3 logical px track, `src/text/audio_preview/card.rs::BAR_PIXELS`).
pub(super) const AUDIO_COMMAND_BAR_REVEAL_PIXELS: f32 = 16.0;

/// The window-local row range `(top, bottom)` (half-open `bottom`) within which the pointer
/// reveals the sound card's command bar, or `None` when `audio_preview::control_box` cannot lay
/// the boxes out (no DC/metrics).
/// Range = union of the `Seek` (bar band) and `Previous` (button) boxes, shifted by
/// `pinned_media_band_rows(pin).0`, widened by
/// `logical_px(pin.dpi, AUDIO_COMMAND_BAR_REVEAL_PIXELS)` on each side. WHY: a pointer on the
/// artwork's own rows must not pop a row of controls over the picture (see
/// `pin_audio_control_revealed`).
pub(super) fn pin_audio_command_bar_band(pin: &PinnedPreview) -> Option<(i32, i32)> {
    let width = (pin.content.2 - pin.content.0).max(1) as u32;
    let options = pinned_audio_options(pin);
    let bar = audio_preview::control_box(CardControl::Seek, width, pin.dpi, options, true)?;
    let button = audio_preview::control_box(CardControl::Previous, width, pin.dpi, options, true)?;

    let (top, _) = pinned_media_band_rows(pin);
    let margin = logical_px(pin.dpi, AUDIO_COMMAND_BAR_REVEAL_PIXELS);

    Some((
        top + bar.top.min(button.top) - margin,
        top + bar.bottom.max(button.bottom) + margin,
    ))
}

/// Whether window row `y` is near enough the card's command bar to light `control`: `true` for
/// the four window buttons (`AlwaysOnTop`, `Detach`, `Minimize`, `Close` — gated instead by
/// `pin_audio_window_buttons_at`), else `y` inside `pin_audio_command_bar_band`.
pub(super) fn pin_audio_control_revealed(
    pin: &PinnedPreview,
    y: i32,
    control: CardControl,
) -> bool {
    if matches!(
        control,
        CardControl::AlwaysOnTop | CardControl::Detach | CardControl::Minimize | CardControl::Close
    ) {
        return true;
    }

    pin_audio_command_bar_band(pin).is_some_and(|(top, bottom)| y >= top && y < bottom)
}

/// Place the sibling windows of a pin's band for a film or model: the pin's film host when the
/// player was begun in it (`pin_film_host::place_the_pin_film_host`), else the mpv player window
/// (moved to `content` with the reorder `pin_holds_the_front` asks for), else
/// `ensure_video_window_topmost` (FFmpeg player, f3d model, anything not mpv).
///
/// mpv: when the pin holds the front (`pin_holds_the_front`), a film already in the topmost band
/// is moved with `SWP_NOZORDER` (no raise — raising first flashes it over the pin's chrome) and
/// one not in it is placed directly below the pin (`HWND_TOPMOST` when the pin handle is invalid);
/// when the pin does not hold the front, the film is put under the pin via `player_insert_after`
/// (`src/ui/preview_window/video_playback.rs::put_player_under_the_pin`). A collapsed pin with
/// no hosted player, or no live player window, is left alone.
pub(super) fn ensure_pinned_sibling_box(content: ScreenRegion) {
    // A player begun in the pin's film host: the host is a top-level `WS_POPUP` window of its own
    // (`pin_film_host::FILM_HOST_CLASS`) at the band; `place_the_pin_film_host` moves it to
    // `the_film_host_box(content)` with no show/z-order change, re-points the thumbnail and strips.
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        unsafe { pin_film_host::place_the_pin_film_host(content) };
        return;
    }

    if pin_is_collapsed() {
        return;
    }

    if video_process_image() == MPV_IMAGE_NAME {
        let hwnd_val = VIDEO_HWND.load(Ordering::SeqCst);
        if hwnd_val == 0 {
            return;
        }
        let hwnd = HWND(hwnd_val as *mut _);
        unsafe {
            if !IsWindow(hwnd).as_bool() {
                return;
            }
            // Pin holds the front: a film already in the topmost band is moved with
            // `SWP_NOZORDER` (order left alone, no frame of the film over the chrome); a film not
            // in the band is inserted right below the pin (`pin`) or at `HWND_TOPMOST` (no pin
            // handle) in the same call. A pin that does not hold the front puts the film under it
            // via `player_insert_after` (`put_player_under_the_pin`), which also drops an mpv
            // window adopted from a hover out of the topmost band; the pair keeps its z-order place.
            if pin_holds_the_front() {
                // Already in the band: move with `SWP_NOZORDER` (raising the film first flashes
                // it over the pin's chrome; see `place_player_window`). Otherwise insert right
                // below the pin (`pin`), or at `HWND_TOPMOST` when no pin handle — one call, no
                // separate raise of each.
                let already = window_holds_the_topmost_band(hwnd);
                let pin = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
                let insert_after = if already || pin.is_invalid() {
                    HWND_TOPMOST
                } else {
                    pin
                };
                let _ = SetWindowPos(
                    hwnd,
                    insert_after,
                    content.0,
                    content.1,
                    (content.2 - content.0).max(1),
                    (content.3 - content.1).max(1),
                    if already {
                        SWP_NOACTIVATE | SWP_NOZORDER | SWP_SHOWWINDOW
                    } else {
                        SWP_NOACTIVATE | SWP_SHOWWINDOW
                    },
                );
            } else {
                let _ = SetWindowPos(
                    hwnd,
                    player_insert_after(),
                    content.0,
                    content.1,
                    (content.2 - content.0).max(1),
                    (content.3 - content.1).max(1),
                    SWP_NOACTIVATE | SWP_SHOWWINDOW,
                );
            }
        }
        return;
    }

    let _ = ensure_video_window_topmost(
        content.0,
        content.1,
        (content.2 - content.0).max(1),
        (content.3 - content.1).max(1),
    );
}
