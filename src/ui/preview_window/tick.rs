//! How long the loop waits between ticks, and what it waits on: the preview channel, the
//! watchdogs that notice a thread which has stopped answering, and the message pump each wait
//! ends at.

use super::*;
pub(super) use crate::app::seam::next_preview_message;
#[cfg(test)]
pub(super) use crate::app::seam::preview_channel_event;
pub(super) use crate::app::seam::send_preview;
pub(super) use crate::app::seam::wait_preview_channel;
pub(crate) use crate::app::seam::wake_preview_loop;
pub(crate) use crate::app::seam::PREVIEW_SENDER;

/// How long the preview thread waits when there is nothing on screen: no preview
/// to animate, nothing to repaint, and no pointer region left to keep in step.
/// The wait is the preview channel rather than a sleep, so a hover is answered
/// the moment it arrives and this interval is only a ceiling on how long a window
/// message — a resume, a display change — waits to be noticed. It is half the
/// Explorer hook's three-second `PREVIEW_STALL_MS`: a loop sitting out one idle
/// wait still reads as working rather than as stalled. The kept-engine idle TTLs
/// (`mpv_resident`, `hover_film_host`) are polled on the tick rather than waited
/// on directly, so a sixty-second TTL expires at most this much late; the five-
/// second idle surface release is capped by its remaining time in the loop so it
/// still fires on time.
pub(super) const IDLE_WAIT_MS: u64 = 1500;
/// How long the preview thread waits when a preview is on screen but nothing in
/// it moves: a static picture or page of text. The wait is the preview channel
/// rather than a sleep, so a Hide/Show answers the moment it arrives and this
/// interval is only a ceiling on polled work (pin key counts, resume flag) and
/// window messages. ~7x/s instead of ~60x/s; pinned static ticks use their own
/// shorter ceiling so caption buttons stay snappy (see the wait below).
pub(super) const STATIC_WAIT_MS: u64 = 150;
/// Ceiling for a static tick while a pin is up: the wait wakes on window input
/// at once (see `wait_preview_channel`), so a drag follows the hand at the
/// pointer's pace rather than at this pace — this stays short so caption
/// buttons still feel instant while waking 3x less often than the frame loop.
pub(super) const STATIC_PIN_WAIT_MS: u64 = 50;
/// How long the preview thread waits between the frames of something that is moving. The wait
/// wakes on window input as well as on this interval, so this is a ceiling and not a rate: a
/// drag follows the hand because the wait ends when the pointer does, not because a tick came
/// round.
pub(super) const FRAME_WAIT_MS: u64 = 16;

/// How long the preview thread waits before it comes round again, which is the loop's whole
/// cadence in one place.
///
/// Four bands, and which one a tick is in is a decision rather than an arithmetic result: it is
/// the difference between a loop that wakes many times a second for the life of the process
/// doing nothing, and one that wakes about twice in three seconds and still answers every button.
///
/// *Nothing on screen* does not answer to its cadence at all. There is nothing to animate,
/// nothing to repaint and nothing left to keep in step, so the wait becomes the preview channel
/// itself and a hover is answered as it arrives rather than on the next tick. `dynamic` and
/// `pinned` are ignored in that band and are named that way rather than left to the caller to
/// work out, because a caller that has to decide which arguments matter has to re-decide the
/// question this answers.
///
/// *Something moving* is the frame rate, and it is held for anything that has a picture to
/// advance: a video, an animation, a sound's card, a transport bar, a spinner.
///
/// *Something still* is the band the two settings above divide, and the split is the whole of
/// the argument for having two: a pinned static document wakes at `STATIC_PIN_WAIT_MS` and a
/// hover's at `STATIC_WAIT_MS`, because a pin's caption carries the buttons that close it and a
/// static preview's carries nothing at all. Three times as often is not three times the CPU —
/// both bands sleep on the channel and wake on input — but it is the difference between a
/// caption that feels instant and one that does not.
///
/// Two commits tuned these numbers and disagreed with each other, which is what a decision
/// with nowhere to be tested goes: there was no place to ask whether the number was still right,
/// so each change was argued from what it seemed to cost.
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

/// Ceiling for a static pinned tick with nothing asked of it: the idle loop's own wait rather than
/// the short pinned cadence above.
///
/// The short ceiling is what keeps a hand's chrome and hover instant, and a window nobody is
/// touching has none of those to answer: no pointer near it, no strip or button or panel or tooltip
/// up, no keyboard claim waiting, no caret blinking, nothing pending. A detached window left
/// standing was waking twenty times a second to read the cursor, the window and the seam for
/// nothing; this is the same window waking about twice in three seconds until a message, a wake or
/// the pointer near it comes back. It is half the Explorer hook's three-second stall bound, so a
/// loop sitting out one of these still reads as working (see `IDLE_WAIT_MS`).
pub(super) const STATIC_PIN_IDLE_WAIT_MS: u64 = 1500;

/// The wait a tick takes: the long idle ceiling where a pin is standing and nothing is asking
/// anything of it, and `wait_ms` otherwise.
///
/// `moving` is anything with a frame to advance or a glide to finish, `pending` is a question out on
/// another thread or in an engine's folder that the next tick is waiting to take the answer of, and
/// `asks_the_pointer` is what `the_pin_asks_the_pointer` answers: something on the pin that the
/// pointer or a clock is asked about rather than told to it by a message.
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

/// Whether this tick takes a full look at the media behind the preview, or trusts the hint.
///
/// A full look is the expensive one — it takes the media lock and reads what is on screen — and
/// a static tick skips it entirely, which is what made the loop cheap enough to run on a
/// battery. Four things force one anyway, and each of them is a way the hint can be wrong:
///
/// * `dynamic` — the hint says something moved, and a hint that is wrong here costs a stale
///   frame rather than a late one.
/// * `a_wait` — a load, a walk, a video's start or a first frame is outstanding, and what is on
///   screen is a stand-in for something that has not arrived.
/// * `generation_moved` — a swap bumps the generation, and a new hover's media is a different
///   answer from the last one's.
/// * `since_the_last_one` — the backstop, and the only one of the four that catches a kind that
///   changes without a swap: streaming frames that land after the fact, which is a file whose
///   type this app only discovers by looking. Without it those frames are noticed on the next
///   swap rather than within half a second, which is a preview that stays a spinner under a
///   stream that is already playing.
///
/// The backstop is the one arm here that exists because of a symptom rather than a principle,
/// and it is also the one most likely to be argued away as a cost — so it is named rather than
/// left as a bare `elapsed()` in a four-hundred-line loop.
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

/// Whether this tick owes the window on screen a paint of its own: it has something to draw, the
/// reveal of a video's first frame is not that something, and nothing has painted the window since
/// this tick's messages were pumped.
///
/// The last of those three is what makes a **resize** one paint a frame rather than two. A hand
/// pulling an edge commits its step — the new box, the picture sampled into it, and the window's own
/// size — in the message that carried the pointer, because the box and the picture in it are one call
/// (`apply_pin_drag`); the tick that follows advances a playing picture and would paint the same
/// window again, a band of the display's worth of pixels a second time for one of the display's
/// frames. What is worth waiting for is the frame the step has not drawn yet, and a frame of delay
/// while the hand is on an edge is cheaper than painting everything twice (see `PIN_PAINTS`).
///
/// A preview that is not a pin never moves that count — a hover's own paints are not counted — so for
/// one this is the question it always was; and a pin whose paint failed is painted by the tick after
/// it, because a paint that did not happen does not count.
pub(super) fn the_pin_owes_a_paint(
    needs_repaint: bool,
    the_reveal_is_this_paint: bool,
    paints_before_the_pump: u64,
) -> bool {
    needs_repaint
        && !the_reveal_is_this_paint
        && PIN_PAINTS.load(Ordering::Relaxed) == paints_before_the_pump
}

/// How often the player's window is put back in front, which is split by what is competing with
/// it for the top of the z-order.
///
/// A pinned video competes with the pin's own window and so keeps the tight band; a hover's
/// video competes with nothing, and re-asserting topmost for a tooltip is five DWM reorders a
/// second spent on a window that was in front when nobody clicked anything. This is the one
/// number in the loop that was moved for that reason alone, and it is two arms of an `if` where
/// the arms are the decision.
pub(super) fn topmost_cadence_ms(pinned: bool) -> u64 {
    if pinned {
        PIN_TOPMOST_REASSERT_MS
    } else {
        HOVER_TOPMOST_REASSERT_MS
    }
}

/// How often the page an engine is drawing is looked for on disk.
///
/// The look is a content probe, a folder index and two cache keys, and it is worth doing
/// several times less often than the loop turns while a render takes seconds. Nothing is
/// gained by asking sooner: a page that has not landed has not landed however often it is
/// looked for, and the spinner turning a little longer is the whole of the cost.
pub(super) const ENGINE_PAGE_POLL: Duration = Duration::from_millis(150);
/// How often the pointer hold region is republished while a static preview is
/// up. The region only changes on show/move/resize/swap/hide, so a slow
/// heartbeat plus an immediate publish on those transitions is the whole of
/// what the hook needs, without the per-tick lock + `GetWindowRect`.
pub(super) const POINTER_HOLD_HEARTBEAT_MS: u64 = 500;
/// How long the pin watchdog waits between checks while a pin stands (see `spawn_pin_watchdog`).
pub(super) const PIN_WATCHDOG_POLL_MS: u64 = 500;
/// Topmost re-assertion cadence split by context: a pinned video needs the
/// tighter band (it competes with the pin's own window), a hover video does
/// not and gets the slow one so DWM is not reordered 5x/s for a tooltip.
pub(super) const PIN_TOPMOST_REASSERT_MS: u64 = 200;
pub(super) const HOVER_TOPMOST_REASSERT_MS: u64 = 1000;
/// How often a static tick still takes one full look at the media, so a kind
/// change that arrives without a swap (streaming frames landing late) is
/// noticed within half a second rather than never.
pub(super) const STATIC_MEDIA_REFRESH_MS: u64 = 500;

// Use AtomicIsize for the HWND pointer (thread-safe)
pub(super) static PREVIEW_HWND: AtomicIsize = AtomicIsize::new(0);

// The preview loop's liveness is the seam's own number now that the hook that watches it is a
// process of its own: an `Instant` is this process's own and cannot be read across that boundary, so
// what crosses is the monotonic tick count of the last tick (see `crate::app::seam::preview_stall_ms`).

/// Note that the preview loop has run a tick — whether the tick did anything or not,
/// since a loop waiting on the channel for a hover is a loop that is working.
pub(super) fn note_preview_alive() {
    crate::app::seam::note_the_preview_ticked();
}

/// The clock the pin's own liveness is read on, and when the loop last turned a tick
/// with a pin up.
///
/// This is a second clock from the one above, and it is a second because the two are read
/// by different watchers for different reasons. The seam's `preview_stall_ms` answers "is the
/// preview loop working at all", and the Explorer hook is what asks it — a loop stopped on an idle
/// channel is a loop that is working. This one answers "is the loop turning while a window
/// the user is looking at is up", which is a much narrower question with a much shorter
/// bound, and nobody inside the loop can ask it: a loop that has stopped is a loop that
/// cannot notice it has stopped (see `spawn_pin_watchdog`).
pub(super) static PIN_ALIVE_MS: AtomicU64 = AtomicU64::new(0);
pub(super) static PIN_CLOCK: Lazy<Instant> = Lazy::new(Instant::now);

/// How long a pin may hold the loop before it is given up on.
///
/// It is generous on purpose, and deliberately so: the loop is a busy one and a pinned
/// window legitimately does work on it — starting a player, laying out a large picture,
/// reading a folder the first time it is walked. A bound that fires on those would close
/// a window out from under a user who was reading it. What it is long enough to outlast is
/// the *repeatable* case: a window that is frozen rather than busy, where the loop is not
/// coming back at all and every button on it is dead.
pub(super) const PIN_STALL_MS: u64 = 20_000;

/// Note that the loop turned a tick with a pin up. One relaxed store per tick (see
/// `note_preview_alive`, which is the same idea for the loop as a whole).
pub(super) fn note_pin_alive() {
    PIN_ALIVE_MS.store(PIN_CLOCK.elapsed().as_millis() as u64, Ordering::Relaxed);
}

/// The pin watchdog's own wake, woken by a pin being installed or ended and by the loop shutting
/// down (see `wake_pin_watchdog`).
static PIN_WATCHDOG_WAKE: Lazy<(Mutex<u64>, Condvar)> =
    Lazy::new(|| (Mutex::new(0), Condvar::new()));

/// Wake the pin watchdog: a pin has come up or gone down, or the run is ending.
pub(super) fn wake_pin_watchdog() {
    let (epoch, wake) = &*PIN_WATCHDOG_WAKE;
    let mut epoch = epoch
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    *epoch = epoch.wrapping_add(1);
    wake.notify_all();
}

/// Watch a pinned window's loop and give up on a window that is not coming back.
///
/// This is the last-resort half of the answer to a pin whose buttons do nothing. The other
/// half is that nothing slow runs on the loop at all (see `PinPlanner`), and this exists for
/// whatever that does not anticipate: a window that cannot be closed is a bug with no way
/// out but restarting the app, and a pin the user can lose is a far better answer than that.
///
/// So it is blunt by design. When the loop has not turned for `PIN_STALL_MS` while a pin is
/// up, the pin is ended from outside the loop, and the loop is left alone — whatever it is
/// stuck in is not something another thread can safely interrupt.
///
/// The take-down is the whole of the road out of a pin and not part of it, because a pin
/// taken down in halves is worse than one not taken down at all: the player's window and the
/// browser's are somebody else's windows, and leaving either standing puts a playing video
/// or a rendered document over the live previews that resume behind it, with no transport
/// bar left to stop them. The bubble is taken down for the same reason — a collapsed pin
/// whose state has been cleared but whose bubble is still on screen is a window nothing
/// will ever take away again.
///
/// The state and the window are one call now, because they were one thing and this thread
/// had drifted a copy of its own: it cleared the pin and two flags and left the keyboard
/// the pin had claimed, the focusable window, and the queued walk all standing. So the
/// caller says why the pin is going rather than choosing a road — `Reason::Hung`, which is
/// the only reason that is not the loop's own tick — and the road is derived from it. What
/// the road changes is what this thread may do of the window directly, which is the pointer
/// (a capture belongs to the thread that took it) and the hide (a window procedure that is
/// the thing being waited on would only make this wait too). Losing this thread costs
/// nothing; losing the only one that can take a window down costs the window.
pub(super) fn spawn_pin_watchdog() {
    std::thread::spawn(|| {
        let (epoch, wake) = &*PIN_WATCHDOG_WAKE;
        while RUNNING.load(Ordering::Acquire) {
            if !pinned() {
                // Nothing to watch: wait until a pin installs or the run ends rather than
                // waking every half second to re-find that out. The clock is left where it
                // is, and the next pin is given a full bound rather than inheriting the age
                // of the last one.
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

            // While a pin stands, look every 500 ms: a pin is the one window the user can lose
            // entirely to a loop that has stopped turning, and the check is one atomic load.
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

            // The whole of what a road out of a pin does, state and window, from whichever
            // end is taking it. The state list was made one list by `end_pin_state_guards`;
            // the window work beside it was still written out by hand here, and *this* copy
            // was the one that drifted — it kept the keyboard the pin had claimed, kept the
            // window focusable, and left the walk a caption button had queued to be answered
            // into a pin that no longer existed, so a pin killed for being hung left a desktop
            // nothing could be clicked on. Both halves are now one call with the reason as its
            // only argument, and the reason is what says which end is taking it (see
            // `pin_window::end_pin`).
            let window = Win32PinWindow;
            let owed = end_pin(Reason::Hung, &window);

            // What is not done on this thread is the window work, because the loop is the
            // thread that owns the windows and this one is the thread that has given up on
            // it. The loop notices the cleared pin on its next turn and takes the windows down
            // itself; a loop that never comes back cannot, which is what the hide below and
            // the message the road posted are for.
            if owed == PinHide::OnItsOwnThread {
                std::thread::spawn(move || window.hide_pin_windows());
            }
        }
    });
}

/// The number of times the window has been taken down, and the lock that makes a
/// take-down and the reveal it races one step rather than two threads writing the
/// window's visibility at once.
///
/// `hide_preview` moves the count there and then, on the Explorer hook's thread,
/// while the frame that puts it up is installed here when a load lands. A
/// load that lands in the moment after the pointer left would otherwise put the
/// preview back up for a file nobody is on any more, to be taken down again by the
/// next tick: the preview that blinks. A load carries the count it was started
/// under, and a hide moves it, so a reveal whose count has moved is refused. It is
/// a comparison and not a wait — nothing here ever holds a preview back from going
/// up, and the window that comes down with the count is posted rather than sent, so
/// a loop that is busy is never a thread the hide waits on (see `hide_preview`).
pub(super) static HIDDEN_EPOCH: Mutex<u64> = Mutex::new(0);

/// The hide count a load starting now is under.
pub(super) fn hidden_epoch() -> u64 {
    match HIDDEN_EPOCH.lock() {
        Ok(epoch) => *epoch,
        Err(poisoned) => *poisoned.into_inner(),
    }
}

/// Whether a hide has moved the count since a load was started: the one comparison that
/// decides whether a load's frame is still wanted (see `HIDDEN_EPOCH`). The hook drops its
/// held-back one-shot hide while a cold press is owed, so an owed press's load keeps the
/// count it started under and its frame stays wanted for the promotion.
pub(super) fn a_hide_moved_the_epoch(hidden_epoch: u64, load_epoch: u64) -> bool {
    hidden_epoch != load_epoch
}

/// Whether a load is still the one the pointer asked for, `hidden` being the guard
/// the caller is holding the answer under (see `HIDDEN_EPOCH`): a hide that has run
/// since the load started is the pointer having left it, and the frame it lands
/// with is not to be shown.
pub(super) fn hover_still_wanted(
    hidden: &Option<MutexGuard<'static, u64>>,
    pl: &PendingLoad,
) -> bool {
    hidden
        .as_ref()
        .map(|epoch| !a_hide_moved_the_epoch(**epoch, pl.hide_epoch))
        .unwrap_or(true)
}

/// Whether the media on screen is holding a frame of a video the media engine plays rather
/// than the placeholder a preview of one is loaded with.
///
/// A video preview is loaded with a frame of the size the layout planned and nothing in it:
/// what the engine decodes is written into that frame, one frame at a time, from the first
/// one the engine hands over (see `take_native_video_frame`). Nothing is taken from it at
/// all until the engine has reported that it has one — a surface the engine has not drawn
/// into is not a transparent placeholder but a rectangle of zeros, and a frame taken from
/// one is an opaque picture of nothing (see `video_player::Session::copy_into`) — so the
/// placeholder never reaches a screen, and this is the question whose answer holds the reveal
/// back instead (see `FirstFrameWait`), and what a preview already on screen is asked before
/// it is painted again for one.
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

/// How long a carried drag follows a hand that has stopped moving before the tick is given back.
///
/// Long enough that a hand which pauses between movements — which is most of them, and all of them
/// at the moments a window is being lined up — is not mistaken for one that has let go, and short
/// enough that a drag left down over a window nobody is touching is a pause rather than a thread
/// that has stopped turning.
pub(super) const PIN_DRAG_HAND_RESTED: Duration = Duration::from_millis(150);

/// Give the window procedures this thread owns their turn, without blocking on them.
///
/// The loop drains its own queue at the top of every tick, and a drag that is being carried is a
/// tick that may not come round for a while (see `carry_pin_drag_with_the_hand`), so the drain
/// comes in here too. It is the same drain, which is the point: a window being carried must go on
/// answering everything a window answers, since a window that stops answering is the fault this
/// whole arrangement of ends exists to prevent (see `settle_pinned_engine_drag`).
pub(super) fn pump_window_messages() {
    let mut msg = MSG::default();

    unsafe {
        while PeekMessageW(&mut msg, None, 0, 0, PM_REMOVE).as_bool() {
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
}

/// How long a carry of a pinned drag may hold the loop before the tick is given it back.
///
/// Long enough that a hand dragging a window across a 4K display is carried the whole way at
/// the pointer's own rate, and short enough that a window left held down over something nobody
/// is touching is a pause rather than a loop that has stopped answering. It is the outer bound
/// the stillness test never provided: that one ends a carry when the hand stops, and says
/// nothing about a hand that never does.
pub(super) const PIN_DRAG_WAIT_MS: u64 = 2_000;

/// The shortest a wait for the compositor can come back in and still have paced anything: a flush
/// that returns in less than this is a compositor with nothing to draw rather than a display that
/// drew in no time at all.
///
/// It is not about how long a frame takes — the display this was written on draws one in 6.94 ms and
/// a 60 Hz one in 16.7 — but about the difference between an answer and no answer, and the number is
/// a floor well under any display's period and well over a call that returned without waiting.
///
/// A tick that is not paced by the compositor is a tick that says so: the loop keeps its own wait
/// (see `wait_for_the_compositor`), so a session where the compositor has nothing to draw is a
/// session that turns at the cadence it turned at before rather than one that spins.
pub(super) const COMPOSITOR_FRAME_FLOOR: Duration = Duration::from_millis(1);

/// Whether a wait for the compositor is what paced this tick: that it answered at all, and that the
/// answer was a frame rather than a return that came straight back.
pub(super) fn compositor_paced_the_tick(flushed: bool, took: Duration) -> bool {
    flushed && took >= COMPOSITOR_FRAME_FLOOR
}

/// Wait for the frame the compositor is about to put on the screen, or for a preview message,
/// whichever comes first.
///
/// It is what paces a wheel zoom's travel, and the whole of why it exists is what a *sleep* is not:
/// a travel is a movement, and a movement's frames are worth taking as often as the display can show
/// them. The loop's own wait is `FRAME_WAIT_MS`, which is 62 frames a second even when it comes back
/// exactly when it is asked to — and it does not: a timeout is rounded up to the system timer's own
/// tick, which is 15.6 ms unless something in the process asks for it otherwise, so a wait of 16 ms
/// comes back in 31. Measured through this loop's own function it is 27.8 ms, which is 36 frames a
/// second, against 6.94 ms — the display's own period, worst 7.10 over 300 calls — for a flush.
///
/// Nothing about the *clock* a travel is measured by changes: the frame is still however long the
/// last tick took, and it is now the display's period rather than a timer's. A tick that took longer
/// than a frame is clamped by the release itself (see `PIN_ZOOM_LONGEST_FRAME`), so a compositor that
/// stalls drops a frame rather than putting a jump in the travel.
///
/// The channel is polled after the flush rather than blocked on, for the reason the same poll is in
/// `wait_preview_channel`: a hover, a walk or a key that arrived while the flush was in progress is
/// answered on the tick that follows it.
pub(super) fn wait_for_the_compositor(
    rx: &Receiver<PreviewMessage>,
    wait_ms: u64,
) -> Option<PreviewMessage> {
    let flush_began = Instant::now();
    // Safety: a call with no arguments and no state of its own, which asks the compositor to flush
    // the frame it has and answers whether it could.
    let flushed = unsafe { DwmFlush() }.is_ok();

    if !compositor_paced_the_tick(flushed, flush_began.elapsed()) {
        return wait_preview_channel(rx, wait_ms);
    }

    wait_preview_channel(rx, 0)
}
