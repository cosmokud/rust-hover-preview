//! Preview-loop cadence and liveness: wait-band constants and helpers, compositor pacing, the pin
//! watchdog and the hide-epoch race guard.
//!
//! Re-exports the `crate::app::seam` channel API the loop uses (`send_preview`,
//! `wait_preview_channel`, `next_preview_message`, `wake_preview_loop`, `PREVIEW_SENDER`);
//! `preview_channel_event` is test-only.

use super::*;
pub(super) use crate::app::seam::next_preview_message;
#[cfg(test)]
pub(super) use crate::app::seam::preview_channel_event;
pub(super) use crate::app::seam::send_preview;
pub(super) use crate::app::seam::wait_preview_channel;
pub(crate) use crate::app::seam::wake_preview_loop;
pub(crate) use crate::app::seam::PREVIEW_SENDER;

/// Wait ceiling when nothing is on screen (`!session.is_showing() && pending_load.is_none()`).
///
/// UNIT: ms. The wait is `wait_preview_channel` (channel event + `MsgWaitForMultipleObjectsEx`
/// with `QS_ALLINPUT`), not a sleep: a preview message or queued window input returns at once, so
/// this is only a ceiling on polled work. WHY 1500: half the Explorer hook's stall bound
/// (`src/shell/explorer_hook/view_sort.rs::PREVIEW_STALL_MS` = 3000 ms), so a loop sitting out one
/// idle wait still reads as alive. Polled on the tick: `mpv_resident::tick` and
/// `hover_film_host::tick_the_warm_model` TTLs (`MPV TTL`/`F3D TTL`, default `EngineIdle::Away`
/// with `afk_timer_seconds` 60), so such a TTL can expire up to this much late.
/// `IDLE_SURFACES_AFTER` (5 s, `src/ui/preview_window/event_loop.rs`) is not left to this ceiling:
/// the idle wait is capped at its remaining time.
pub(super) const IDLE_WAIT_MS: u64 = 1500;
/// Wait ceiling for an on-screen preview that is static (nothing moving, no pin).
///
/// UNIT: ms (~6.7/s vs ~62/s at `FRAME_WAIT_MS`). The wait is `wait_preview_channel`: channel
/// messages and queued window input return at once; this bounds polled work only (pin key counts,
/// `PIN_RESUMED`, etc.). A static pin uses the shorter `STATIC_PIN_WAIT_MS` instead
/// (`wait_before_the_next_tick`).
pub(super) const STATIC_WAIT_MS: u64 = 150;
/// Wait ceiling for a static on-screen tick while a pin is up.
///
/// UNIT: ms; ~3x less often than `FRAME_WAIT_MS` (16 ms). Short so caption buttons and hover
/// chrome still feel instant; window input wakes `wait_preview_channel` at once, and a
/// hook-carried drag runs its own pointer-rate loop
/// (`src/ui/preview_window/pin_drag.rs::carry_pin_drag_with_the_hand`).
pub(super) const STATIC_PIN_WAIT_MS: u64 = 50;
/// Wait ceiling while something is moving (video/animation frame, sound card, spinner, glide,
/// travel, pan).
///
/// UNIT: ms (16 ms ~ 60 Hz). `wait_preview_channel` also wakes on channel messages and queued
/// window input, so this is a ceiling, not a rate. Wheel travel and pan replace this wait with
/// `wait_for_the_compositor` (`src/ui/preview_window/event_loop.rs`).
pub(super) const FRAME_WAIT_MS: u64 = 16;

/// Wait ceiling for the next tick from its three classifications; the loop's cadence in one place.
///
/// ORDER of bands: `nothing_on_screen` -> `IDLE_WAIT_MS` (`dynamic`/`pinned` ignored; the idle
/// branch of `src/ui/preview_window/event_loop.rs` passes `(true, false, pinned())`); else
/// `dynamic` -> `FRAME_WAIT_MS`; else `pinned` -> `STATIC_PIN_WAIT_MS` (50 ms so pin caption
/// buttons stay snappy); else `STATIC_WAIT_MS` (150 ms).
///
/// WHY two static bands: only a pin's caption carries buttons; a static hover's carries nothing.
/// Both sleep on the channel and wake on input, so the difference is latency, not CPU.
/// CONTRACT: callers layer further caps on the result (custom preview settling, deferred hide
/// deadline, idle surface release, `the_wait_a_tick_takes`). A static pinned tick with nothing
/// asking anything of it is lengthened to `STATIC_PIN_IDLE_WAIT_MS` by `the_wait_a_tick_takes`.
pub(super) fn wait_before_the_next_tick(
    nothing_on_screen: bool,
    dynamic: bool,
    pinned: bool,
) -> u64 {
    if nothing_on_screen {
        IDLE_WAIT_MS
    } else if dynamic {
        FRAME_WAIT_MS
    } else if pinned {
        STATIC_PIN_WAIT_MS
    } else {
        STATIC_WAIT_MS
    }
}

/// Wait ceiling for a static pinned tick with nothing to answer (`the_wait_a_tick_takes`).
///
/// UNIT: ms (1500 = ~2 ticks per 3 s, same as `IDLE_WAIT_MS`; half the Explorer hook's 3000 ms
/// `PREVIEW_STALL_MS`). Applies only when `!moving && pinned && !pending && !asks_the_pointer`
/// (no pointer near, no strip/button/panel/tooltip, no keyboard claim lag, no caret blink, nothing
/// pending): a detached pin otherwise wakes every `STATIC_PIN_WAIT_MS` (20/s) to read the pointer,
/// window and seam for nothing. Any preview message, `wake_preview_loop` or queued input returns
/// the wait at once.
pub(super) const STATIC_PIN_IDLE_WAIT_MS: u64 = 1500;

/// Returns `wait_ms.max(STATIC_PIN_IDLE_WAIT_MS)` when `!moving && pinned && !pending &&
/// !asks_the_pointer`, else `wait_ms`.
///
/// CONTRACT: caller passes `asks_the_pointer = pinned() && !moving && !pending &&
/// the_pin_asks_the_pointer()` (`src/ui/preview_window/pin_chrome_layout.rs`);
/// `the_pin_asks_the_pointer` covers keyboard claim without focus, open find bar, blinking caret,
/// playlist search focus, pointer near the pin, and pin chrome/drag/tooltip/menu state.
/// `moving`: frame to advance or glide to finish. `pending`: answer awaited from another thread or
/// engine folder (relayout, swap hold, video probe, page render, owed grace deadlines).
pub(super) fn the_wait_a_tick_takes(
    wait_ms: u64,
    moving: bool,
    pinned: bool,
    pending: bool,
    asks_the_pointer: bool,
) -> u64 {
    if !moving && pinned && !pending && !asks_the_pointer {
        wait_ms.max(STATIC_PIN_IDLE_WAIT_MS)
    } else {
        wait_ms
    }
}

/// Whether this tick takes a full media look (locks `CURRENT_MEDIA`) instead of trusting the
/// dynamic hint; a static tick skips the lock entirely.
///
/// Four forcing conditions: `dynamic_hint` (something may be moving: a stale skip costs a stale
/// frame, not a late one); `a_wait` (outstanding load/walk/video start/first frame: screen holds a
/// stand-in); `generation_moved` (a swap bumped the generation: new hover, new media);
/// `since_the_last_one >= STATIC_MEDIA_REFRESH_MS` (500 ms backstop for a kind change without a
/// swap, e.g. streaming frames landing late for a file whose type was discovered by looking).
/// WHY the backstop is explicit: without it those frames are only noticed at the next swap
/// (spinner over an already-playing stream); do not delete it as a redundant `elapsed()`.
pub(super) fn needs_a_full_media_look(
    dynamic_hint: bool,
    a_wait: bool,
    generation_moved: bool,
    since_the_last_one: Duration,
) -> bool {
    dynamic_hint
        || a_wait
        || generation_moved
        || since_the_last_one >= Duration::from_millis(STATIC_MEDIA_REFRESH_MS)
}

/// Whether this tick paints the on-screen window: `needs_repaint`, not the first-frame reveal
/// paint, and `PIN_PAINTS` unchanged since before the message pump.
///
/// GOTCHA: `PIN_PAINTS` is incremented unconditionally by `render_pinned_preview_at` (even when
/// `UpdateLayeredWindow` fails; `src/ui/preview_window/paint.rs::PIN_PAINTS`), and NOT by hover
/// paints. So a resize step painted in the message pump
/// (`src/ui/preview_window/pin_geometry.rs::apply_pin_drag`) suppresses this tick's duplicate
/// paint (one paint per resize frame); a hover only answers to `needs_repaint`. The reveal of a
/// held-back video first frame is excluded because its arm paints at the hover's layout box
/// (`FirstFrameWait`, `src/ui/preview_window/video_playback.rs`).
pub(super) fn the_pin_owes_a_paint(
    needs_repaint: bool,
    the_reveal_is_this_paint: bool,
    paints_before_the_pump: u64,
) -> bool {
    needs_repaint
        && !the_reveal_is_this_paint
        && PIN_PAINTS.load(Ordering::Relaxed) == paints_before_the_pump
}

/// Player topmost re-assert cadence: `PIN_TOPMOST_REASSERT_MS` (200 ms) when pinned, else
/// `HOVER_TOPMOST_REASSERT_MS` (1000 ms).
///
/// WHY split: a pinned video competes with the pin's own window (tight band); a hover video
/// competes with nothing, and re-asserting at 5/s would be needless DWM reorders for a tooltip.
/// Caller: `src/ui/preview_window/event_loop.rs` topmost block.
pub(super) fn topmost_cadence_ms(pinned: bool) -> u64 {
    if pinned {
        PIN_TOPMOST_REASSERT_MS
    } else {
        HOVER_TOPMOST_REASSERT_MS
    }
}

/// Global throttle for `engine_page_answer`: how often engine pages are looked for on disk.
///
/// UNIT: `Duration` (150 ms). The look costs a content probe, folder index and two cache
/// metadata reads; one `LAST_ASKED` clock is shared across paths
/// (`src/ui/preview_window/engine_render.rs::engine_page_answer`), so within this window any call
/// returns `None` ("poll again", not "no page"). Callers: `page_render_pending` and the pin
/// awaiting box in `src/ui/preview_window/event_loop.rs`.
pub(super) const ENGINE_PAGE_POLL: Duration = Duration::from_millis(150);
/// Heartbeat for republishing the pointer hold region while a preview is up.
///
/// UNIT: ms. `publish_pointer_hold` is called on a `(showing, pending_load, pinned, generation,
/// pinned window box)` key change plus this heartbeat, not per paint or per tick, avoiding
/// per-tick `CURRENT_MEDIA` locks and `GetWindowRect` (`src/ui/preview_window/event_loop.rs`).
/// Caller: `src/ui/preview_window/pointer.rs::publish_pointer_hold`.
pub(super) const POINTER_HOLD_HEARTBEAT_MS: u64 = 500;
/// Poll interval of the pin watchdog while a pin stands (`spawn_pin_watchdog`).
///
/// UNIT: ms. Each wake is one condvar `wait_timeout` (released early by `wake_pin_watchdog`) and
/// one atomic load; with no pin the watchdog blocks on the condvar with no timeout.
pub(super) const PIN_WATCHDOG_POLL_MS: u64 = 500;
/// Topmost re-assert cadence for a pinned video (competes with the pin window). UNIT: ms.
pub(super) const PIN_TOPMOST_REASSERT_MS: u64 = 200;
/// Topmost re-assert cadence for a hover video (no competitor; avoids 5/s DWM reorders). UNIT: ms.
pub(super) const HOVER_TOPMOST_REASSERT_MS: u64 = 1000;
/// Backstop interval for a static tick's full media look: catches a kind change without a swap
/// (streaming frames landing late) within this window (`needs_a_full_media_look`). UNIT: ms.
pub(super) const STATIC_MEDIA_REFRESH_MS: u64 = 500;

/// The preview's layered window (`PREVIEW_CLASS`) as an `AtomicIsize` handle; stored once at loop
/// start (`src/ui/preview_window/event_loop.rs`) and never cleared (0 before creation).
// WHY: stored as an atomic so any thread may load it without a lock; HWNDs are pointer-sized.
pub(super) static PREVIEW_HWND: AtomicIsize = AtomicIsize::new(0);

// Loop liveness lives in the seam, not here: the Explorer hook is another process and cannot read
// this process's `Instant`; what crosses is the monotonic tick count stored by
// `crate::app::seam::note_the_preview_ticked` and read by `crate::app::seam::preview_stall_ms`.

/// Records that the preview loop turned a tick (whether or not it did work) by storing
/// `tick_millis()` in `crate::app::seam::PREVIEW_ALIVE_TICK_MS`; read cross-process by
/// `crate::app::seam::preview_stall_ms` (Explorer hook stall sweep). Called once per tick and by
/// the bubble drag carry (`src/ui/preview_window/pin_bubble.rs`).
pub(super) fn note_preview_alive() {
    crate::app::seam::note_the_preview_ticked();
}

/// Pin liveness clock, separate from the seam's loop-stall counter: `PIN_CLOCK.elapsed().as_millis()`
/// stored by `note_pin_alive` each tick while pinned (and on pin install / during a drag carry).
///
/// WHY separate: the seam's `preview_stall_ms` answers "is the loop working at all" for the
/// Explorer hook (an idle loop counts as working); this answers "is the loop turning while a pin
/// the user is looking at is up" for `spawn_pin_watchdog`, with `PIN_STALL_MS` as its bound. Only
/// another thread can watch it — a loop that stopped cannot notice it stopped.
/// UNIT: ms since `PIN_CLOCK` creation (process-local `Instant`; not cross-process).
pub(super) static PIN_ALIVE_MS: AtomicU64 = AtomicU64::new(0);
/// Origin for `PIN_ALIVE_MS` and the watchdog's stall check (`spawn_pin_watchdog`).
pub(super) static PIN_CLOCK: Lazy<Instant> = Lazy::new(Instant::now);

/// Maximum age of `PIN_ALIVE_MS` before the pin watchdog ends the pin (`Reason::Hung`).
///
/// UNIT: ms (20 s). Generous because the loop legitimately does slow work for a pin (starting a
/// player, laying out a large picture, first folder walk); must outlast those and still catch the
/// repeatable frozen-loop case where the loop never comes back and every button is dead.
pub(super) const PIN_STALL_MS: u64 = 20_000;

/// Stamps `PIN_ALIVE_MS` with `PIN_CLOCK.elapsed()` (Relaxed); one store per tick while pinned,
/// plus `src/ui/preview_window/pin_window.rs::publish_pin_up` (resets the bound on pin install) and
/// `src/ui/preview_window/pin_drag.rs::carry_pin_drag_with_the_hand` (each carry pass).
pub(super) fn note_pin_alive() {
    PIN_ALIVE_MS.store(PIN_CLOCK.elapsed().as_millis() as u64, Ordering::Relaxed);
}

/// Pin watchdog wake: `(epoch, condvar)`. The epoch bumps on pin install/end
/// (`src/ui/preview_window/pin_window.rs::publish_pin_up`) and loop exit
/// (`src/ui/preview_window/event_loop.rs`); `spawn_pin_watchdog` also uses the epoch change to
/// detect a wake during its poll wait.
static PIN_WATCHDOG_WAKE: Lazy<(Mutex<u64>, Condvar)> =
    Lazy::new(|| (Mutex::new(0), Condvar::new()));

/// Bumps the watchdog epoch under its mutex and `notify_all`: call on pin install/end
/// (`src/ui/preview_window/pin_window.rs::publish_pin_up`) and loop shutdown
/// (`src/ui/preview_window/event_loop.rs`).
pub(super) fn wake_pin_watchdog() {
    let (epoch, wake) = &*PIN_WATCHDOG_WAKE;
    let mut epoch = epoch
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    *epoch = epoch.wrapping_add(1);
    wake.notify_all();
}

/// Starts the pin watchdog thread: ends a pin whose loop has stopped ticking for `PIN_STALL_MS`.
///
/// WHAT: while `RUNNING`, if `!pinned()` it blocks on `PIN_WATCHDOG_WAKE` with no timeout (no
/// polling while no pin); while a pin stands it wakes on the condvar or every
/// `PIN_WATCHDOG_POLL_MS` (500 ms). If `PIN_CLOCK.elapsed() - PIN_ALIVE_MS >= PIN_STALL_MS` it
/// calls `src/ui/preview_window/pin_window.rs::end_pin(Reason::Hung, &Win32PinWindow)` and, when
/// that returns `PinHide::OnItsOwnThread`, spawns `hide_pin_windows` on a fresh thread.
///
/// WHY blunt: `Reason::Hung` is the only exit not driven by the loop's own tick; it exists for a
/// pinned window whose buttons do nothing because the loop is not coming back. Nothing slow runs
/// on the loop (slow pin work goes to `src/ui/preview_window/pin_walk.rs::PinJob` /
/// `spawn_pin_planner`), so this is only the last resort.
/// INVARIANT: teardown is one call (`end_pin`) for both ends, so the watchdog cannot leave a
/// keyboard claim, queued walk, focusable window, player/browser window or bubble standing. The
/// watchdog thread must not wait on the loop: `Reason::Hung` derives `PinExit::Watchdog`, which
/// skips `ReleaseCapture` (capture is per-thread), hides the bubble on a spawned thread, posts
/// `WM_PIN_RELEASE_POINTER` instead of sending, and returns `PinHide::OnItsOwnThread` so the
/// window hide runs on a spawned thread.
/// ORDER: `publish_pin_up(true)` calls `note_pin_alive()` for the new pin, and the no-pin branch
/// leaves `PIN_ALIVE_MS` alone, so the next pin starts with a full bound.
pub(super) fn spawn_pin_watchdog() {
    std::thread::spawn(|| {
        let (epoch, wake) = &*PIN_WATCHDOG_WAKE;
        while RUNNING.load(Ordering::Acquire) {
            if !pinned() {
                // Nothing to watch: block on the condvar (no timeout) until a pin installs or
                // the run ends. `PIN_ALIVE_MS` is untouched here; `publish_pin_up(true)` stamps
                // it for the next pin, giving it a full `PIN_STALL_MS` bound.
                let mut observed = epoch
                    .lock()
                    .unwrap_or_else(|poisoned| poisoned.into_inner());
                if pinned() || !RUNNING.load(Ordering::Acquire) {
                    continue;
                }
                let seen = *observed;
                while *observed == seen && !pinned() && RUNNING.load(Ordering::Acquire) {
                    observed = wake
                        .wait(observed)
                        .unwrap_or_else(|poisoned| poisoned.into_inner());
                }
                continue;
            }

            // While a pin stands, poll every PIN_WATCHDOG_POLL_MS (500 ms); the check is one
            // atomic load. A condvar wake (pin ended/installed, loop exit) skips the check.
            let observed = epoch
                .lock()
                .unwrap_or_else(|poisoned| poisoned.into_inner());
            if !pinned() || !RUNNING.load(Ordering::Acquire) {
                continue;
            }
            let seen = *observed;
            let (observed, timeout) = wake
                .wait_timeout(observed, Duration::from_millis(PIN_WATCHDOG_POLL_MS))
                .unwrap_or_else(|poisoned| poisoned.into_inner());
            let woken_by_change = *observed != seen;
            drop(observed);
            if !RUNNING.load(Ordering::Acquire)
                || !pinned()
                || woken_by_change
                || !timeout.timed_out()
            {
                continue;
            }

            let now = PIN_CLOCK.elapsed().as_millis() as u64;
            if now.saturating_sub(PIN_ALIVE_MS.load(Ordering::Relaxed)) < PIN_STALL_MS {
                continue;
            }

            // INVARIANT: one teardown call for state and window, with the reason selecting the
            // road (`Reason::Hung` -> `PinExit::Watchdog`); do not inline a partial teardown
            // here — a partial one leaves a keyboard claim, a focusable window or a queued walk
            // behind (`src/ui/preview_window/pin_window.rs::end_pin`).
            let window = Win32PinWindow;
            let owed = end_pin(Reason::Hung, &window);

            // CONTRACT: `OnItsOwnThread` -> hide the pin windows on a fresh thread; the loop
            // takes them down itself on its next turn if it comes back, and `end_pin` has
            // already posted `WM_PIN_RELEASE_POINTER` for its capture.
            if owed == PinHide::OnItsOwnThread {
                std::thread::spawn(move || window.hide_pin_windows());
            }
        }
    });
}

/// Hide epoch: incremented by `src/ui/preview_window/requests.rs::hide_preview` on the Explorer
/// hook thread whenever a hover is dismissed; the mutex makes the increment and the reveal check
/// one step.
///
/// RACE: `hide_preview` bumps the count immediately (and calls `ShowWindowAsync` + posts `Hide`),
/// while a load started earlier installs its frame later when it lands; without the count that
/// load would re-show a preview for a pointer that already left (blink). A load snapshots
/// `hidden_epoch()` into `PendingLoad::hide_epoch` at start, and a reveal/install is refused when
/// `a_hide_moved_the_epoch` sees the count moved (`hover_still_wanted`).
/// GOTCHA: comparison, not a wait; `hide_preview` never blocks a busy loop (window hide is posted).
/// Everything sharing the lock (`HIDDEN_EPOCH`, pointer item box in `hide_preview`) is written
/// under it together.
pub(super) static HIDDEN_EPOCH: Mutex<u64> = Mutex::new(0);

/// Current hide count; a load starting now records it in `PendingLoad::hide_epoch`. Poisoned lock
/// yields the inner value.
pub(super) fn hidden_epoch() -> u64 {
    match HIDDEN_EPOCH.lock() {
        Ok(epoch) => *epoch,
        Err(poisoned) => *poisoned.into_inner(),
    }
}

/// Whether a hide moved `HIDDEN_EPOCH` since the load started (`hidden_epoch != load_epoch`):
/// the comparison behind `hover_still_wanted` (see `HIDDEN_EPOCH`).
/// XREF: the Explorer hook skips its held-back one-shot hide while a cold pin promotion is owed
/// (`src/shell/explorer_hook/main_loop.rs::a_hold_back_hide_is_taken`), so an owed press's load
/// keeps its epoch and its frame stays wanted for the promotion.
pub(super) fn a_hide_moved_the_epoch(hidden_epoch: u64, load_epoch: u64) -> bool {
    hidden_epoch != load_epoch
}

/// Whether a landed load is still wanted for the pointer: `false` iff `HIDDEN_EPOCH` moved since
/// `pl.hide_epoch`. `hidden` is the caller-held lock guard (must be held across the check and the
/// install; `src/ui/preview_window/paint.rs`, `src/ui/preview_window/event_loop.rs`).
/// CONTRACT: `None` guard (lock failed) answers `true` (fail open); `true` means the epoch matched.
pub(super) fn hover_still_wanted(
    hidden: &Option<MutexGuard<'static, u64>>,
    pl: &PendingLoad,
) -> bool {
    hidden
        .as_ref()
        .map(|epoch| !a_hide_moved_the_epoch(**epoch, pl.hide_epoch))
        .unwrap_or(true)
}

/// Whether the on-screen media is a native video holding a real engine frame rather than its
/// dark-gray placeholder.
///
/// CONTRACT: true iff `media_type.is_native_video()` and `current_frame_is_opaque()`
/// (`src/ui/preview_window/media_data.rs::MediaData::current_frame_is_opaque`); `false` on
/// poisoned lock or no media. The placeholder
/// (`src/ui/preview_window/load.rs::load_video_thumbnail`) is BGRA 40 in every channel (not
/// opaque); `src/ui/preview_window/media_data.rs::take_native_video_frame` overwrites it and forces
/// `opaque = true` only when `video_player::copy_frame_into` returns `Some` — the engine's surface
/// is zeros until `FIRSTFRAMEREADY`, and an early transfer would return an opaque picture of
/// nothing (`src/readers/video_player/session.rs::Session::copy_into`), so nothing is taken before
/// the engine reports a frame.
/// Callers: `first_frame_lands` and the `FirstFrameWait` reveal arm in
/// `src/ui/preview_window/event_loop.rs` (`src/ui/preview_window/video_playback.rs::FirstFrameWait`).
pub(super) fn media_holds_a_frame() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .map(|media| media.media_type.is_native_video() && media.current_frame_is_opaque())
        })
        .unwrap_or(false)
}

/// Stillness threshold for `src/ui/preview_window/pin_drag.rs::carry_pin_drag_with_the_hand`: if
/// the applied drag position has not changed for this long, the pointer-rate carry ends and
/// returns to the tick (the drag stays armed until the button level reads up,
/// `settle_pinned_engine_drag`).
///
/// UNIT: `Duration` (150 ms). Long enough not to drop out of the carry on ordinary pauses between
/// pointer moves, short enough not to keep the pointer-rate loop running after the hand stops.
pub(super) const PIN_DRAG_HAND_RESTED: Duration = Duration::from_millis(150);

/// Drains this thread's window queue (`PeekMessageW(PM_REMOVE)` -> `TranslateMessage` ->
/// `DispatchMessageW`), same drain as the top of the loop's tick, without blocking.
///
/// WHY: a hook-carried drag runs a pointer-rate loop inside a tick
/// (`src/ui/preview_window/pin_drag.rs::carry_pin_drag_with_the_hand`), during which the loop's
/// own drain does not come round; the carried window must keep answering its messages.
/// Caller: `src/ui/preview_window/pin_drag.rs::Carry::pump_window_messages` (re-entrancy guarded).
pub(super) fn pump_window_messages() {
    let mut msg = MSG::default();

    unsafe {
        while PeekMessageW(&mut msg, None, 0, 0, PM_REMOVE).as_bool() {
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
}

/// Outer deadline for a drag carry (`carry_pin_drag_with_the_hand`): past it the tick carries the
/// drag at its own cadence instead of the pointer-rate loop.
///
/// UNIT: ms (2000). Long enough to carry a drag across a 4K display at pointer rate; complementary
/// to `PIN_DRAG_HAND_RESTED` (that ends the carry when the hand stops, this when it never does).
/// Same 2000 ms bound as `src/ui/preview_window/pin_bubble.rs::PIN_BUBBLE_DRAG_CARRY_MS`.
pub(super) const PIN_DRAG_WAIT_MS: u64 = 2_000;

/// Minimum `DwmFlush` elapsed time that counts as a display frame (`compositor_paced_the_tick`):
/// a flush returning faster than this means the compositor had nothing to draw, not a 1 ms frame.
///
/// UNIT: `Duration` (1 ms). Chosen as well under any display's period and well over a call that
/// returned without waiting (144 Hz frame = 6.94 ms, 60 Hz = 16.7 ms); the test
/// `src/ui/preview_window/tests/cache.rs::a_compositor_frame_is_only_the_pace_of_a_tick_that_was_drawn`
/// pins it below 7 ms. A tick the compositor did not pace falls back to `wait_preview_channel`
/// with the loop's own `wait_ms` (`wait_for_the_compositor`) rather than spinning.
pub(super) const COMPOSITOR_FRAME_FLOOR: Duration = Duration::from_millis(1);

/// Whether `DwmFlush` paced this tick: `flushed` (the call succeeded) and `took >=
/// COMPOSITOR_FRAME_FLOOR`.
pub(super) fn compositor_paced_the_tick(flushed: bool, took: Duration) -> bool {
    flushed && took >= COMPOSITOR_FRAME_FLOOR
}

/// Waits one display frame via `DwmFlush`, then polls the preview channel without blocking; falls
/// back to `wait_preview_channel(rx, wait_ms)` when the flush did not pace
/// (`compositor_paced_the_tick` false).
///
/// WHY: paces wheel-zoom travel and picture pan (`src/ui/preview_window/event_loop.rs`; resize
/// steps call `DwmFlush` directly, `src/ui/preview_window/pin_geometry.rs::apply_pin_drag`). A
/// `FRAME_WAIT_MS` sleep is rounded up to the 15.6 ms system timer tick (16 ms asked -> ~31 ms;
/// measured ~27.8 ms through this loop, ~36 fps) whereas `DwmFlush` returns at the display period
/// (6.94 ms on a 144 Hz display, worst 7.10 ms over 300 calls).
/// CONTRACT: travel timing still uses the real elapsed tick;
/// `src/ui/preview_window/pin_zoom.rs::released_share` clamps a late tick to
/// `PIN_ZOOM_LONGEST_FRAME` so a stalled compositor drops a frame rather than jumping.
/// ORDER: poll after the flush (`wait_preview_channel(rx, 0)`) rather than blocking on the channel,
/// so a hover/walk/key that arrived during the flush is answered on the next tick.
/// SAFETY: `DwmFlush` takes no arguments and touches no app state.
pub(super) fn wait_for_the_compositor(
    rx: &Receiver<PreviewMessage>,
    wait_ms: u64,
) -> Option<PreviewMessage> {
    let flush_began = Instant::now();
    // SAFETY: `DwmFlush` takes no arguments, touches no app state and reports only whether the
    // compositor accepted the request.
    let flushed = unsafe { DwmFlush() }.is_ok();

    if !compositor_paced_the_tick(flushed, flush_began.elapsed()) {
        return wait_preview_channel(rx, wait_ms);
    }

    wait_preview_channel(rx, 0)
}
