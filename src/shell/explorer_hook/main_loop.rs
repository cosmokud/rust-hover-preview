//! The loop itself: one reading of the pointer, one look at the shell, and every
//! decision taken between them — what is hovered, what a press was, whether the
//! preview in front is still the file under the pointer, and how long to wait before
//! asking any of it again.
//!
//! It is one function and stays one file. `run_explorer_hook` is the whole of it: the
//! state a tick carries is read and written in the branches of that one loop, so
//! lifting the arms into helpers would be a change to the code rather than a move of
//! it, and the alternative — the same loop with the arms pulled out and handed back a
//! struct — is the rewrite this split is not. Everything that can be lifted out on its
//! own has been: what a tick knows, what place it is over, what the pin is watching
//! and what the keyboard is on are each in a file of their own, and this is what is
//! left.

use super::hook_session::{CachedHookConfig, ComGuard, HookSession};
use super::*;
use crate::engines::pdf_viewer::a_documents_window;

/// What the last completed hover tick saw, for deciding whether the hook may back
/// off to the idle cadence (see `hook_is_idle_for_backoff`).
#[derive(Clone, Copy, Default)]
pub(super) struct HookIdleBaseline {
    keyboard_edge_seq: u64,
    click_ticket: u64,
    mouse_action: u64,
    wheel_ticks: u64,
    pin_press_seq: u64,
    cursor: POINT,
    pointer_buttons_down: bool,
    armed: bool,
}

impl HookIdleBaseline {
    /// Record the inputs a completed tick has seen and the cursor point it read.
    pub(super) fn arm(&mut self, cursor: POINT) {
        self.keyboard_edge_seq = crate::shell::key_input::keyboard_edge_seq();
        self.click_ticket = crate::app::seam::click_ticket();
        self.mouse_action = crate::app::seam::last_mouse_action();
        self.wheel_ticks = wheel_input::wheel_tick_count();
        self.pin_press_seq = crate::app::seam::pin_press_seq();
        self.cursor = cursor;
        self.pointer_buttons_down = false;
        self.armed = true;
    }

    pub(super) fn note_pointer_buttons(&mut self, down: bool) {
        self.pointer_buttons_down = down;
    }

    pub(super) fn disarm(&mut self) {
        *self = Self::default();
    }

    pub(super) fn matches_cursor(&self, cursor: POINT) -> bool {
        self.cursor.x == cursor.x && self.cursor.y == cursor.y
    }

    /// Whether a pointer, button, wheel or keyboard edge arrived since this baseline.
    fn inputs_changed(&self) -> bool {
        self.keyboard_edge_seq != crate::shell::key_input::keyboard_edge_seq()
            || self.click_ticket != crate::app::seam::click_ticket()
            || self.mouse_action != crate::app::seam::last_mouse_action()
            || self.wheel_ticks != wheel_input::wheel_tick_count()
            || self.pin_press_seq != crate::app::seam::pin_press_seq()
    }
}

/// Whether the hover tick has nothing to do and may back off to the idle cadence:
/// Explorer is in front, nothing is shown, no hover is pending or settling, no pin
/// stands, and the recent-input grace windows that keep folder/focus probes alive
/// have passed. The caller also requires the cursor point and seam input tickets to be
/// unchanged since the last completed tick.
#[allow(clippy::too_many_arguments)]
pub(super) fn hook_is_idle_for_backoff(
    session: &HookSession,
    pin_up: bool,
    hover_delay: Duration,
    settling_delay: Duration,
    preview_hover: PreviewCursorHover,
    preview_rect: Option<(i32, i32, i32, i32)>,
) -> bool {
    if pin_up
        || session.has_active_preview()
        || session.suspend_preview_until_user_input
        || session.stationary_search_miss_started_at.is_some()
        || !session.stationary_hover_probe_done
        || session.pointer_pause.freezes_pointer()
        || session.engine_page_drag
        || session.suppress_preview_until_cursor_leaves_preview
        || session.was_custom_preview_active
        || preview_rect.is_some()
        || preview_hover.any()
        || preview_hover.custom_active
        || preview_hover.custom_settling
    {
        return false;
    }

    let Some(start) = session.hover_start else {
        return false;
    };
    if start.elapsed() < hover_delay || start.elapsed() < settling_delay {
        return false;
    }

    !should_probe_keyboard_focus(
        session
            .last_keyboard_navigation_input_at
            .map(|at| at.elapsed()),
    ) && !recent_elapsed_within(
        session.last_user_input_at.map(|at| at.elapsed()),
        HOVER_RESOLVER_INPUT_GRACE_MS,
    )
}

/// Main loop for explorer hook
pub fn run_explorer_hook() {
    // Declared before `resolver` so COM interfaces drop before `CoUninitialize`.
    let _com = ComGuard::init_sta();
    // The listing's own selection and focus changes are witnessed by an out-of-context WinEvent
    // hook on a thread of its own, started with this loop and stopped with it: the guard posts its
    // quit and joins it on every exit (see `SelectionEventWatch`).
    let _selection_events = SelectionEventWatch::start();

    // What both paths resolve an item to a file with: one UI Automation client
    // whose property reads are batched into a round trip per element, plus the
    // view that answered last for a window.
    let mut resolver = ItemResolver::new(automation_client());

    let mut session = HookSession::new(
        Instant::now(),
        wheel_input::wheel_tick_count(),
        read_explorer_state(),
    );
    // What this hook watches while a preview is pinned, and nothing at all until one is: the file
    // the pin is showing, where the pointer was the last time it was read, and the item the
    // keyboard is on (see `PinUpdateWatch`).
    let mut pin_watch = PinUpdateWatch::default();
    // The keyboard-edge gates for the loop's two input readers: the `ActiveFocus` navigation and
    // activation reads, and the pinned tick's focus-move reads. Each polls the keyboard only when
    // the hook has seen a keyboard edge since the last poll or the 200 ms fallback resync elapsed,
    // reusing held state between (see `KeyboardPollCache` and `FocusMovePollCache`).
    let mut keyboard_poll = KeyboardPollCache::default();
    let mut focus_move_poll = FocusMovePollCache::default();
    // Whether `Update Preview` was on for the previous pinned tick, and whether the previous
    // tick was a pinned one: the two transitions that drain standing press bits, because the
    // pinned poll skips them while the setting is off and the ActiveFocus poll skips them while
    // a pin is up (see `drain_focus_move_press_bits`).
    let mut pin_update_was_enabled = false;
    let mut was_in_pin_tick = false;
    // The click ticket the last pinned tick answered: a click counted before the pin opened is
    // baselined on the first pinned tick and is no pick of this pin (see `app::seam::click_ticket`).
    let mut seen_click_ticket: u64 = 0;
    // The file the pin is showing, decoded on the seam and reused while its write generation is
    // unchanged (see `seam::PinnedPathReader`).
    let mut pinned_path_reader = crate::app::seam::PinnedPathReader::default();
    // Where the pin's front stands: whether Explorer held the foreground on the last pinned tick,
    // whether a pin was up on it, and whether the pin itself has held the foreground since it came up.
    let mut pin_front = PinFront::default();
    // Safety net for a ffplay process that survived a stop (failed or
    // unconfirmed kill): while nothing is hovered it is re-checked and killed.
    let mut last_video_process_sweep = Instant::now();

    const VIDEO_HOVER_DISMISS_GRACE_MS: u64 = 350;
    const STATIONARY_SEARCH_MISS_HIDE_MS: u64 = 180;
    const VIDEO_PROCESS_SWEEP_MS: u64 = 1000;
    const CUSTOM_GUARD_RECHECK_MS: u64 = 50;
    const ORPHAN_CUSTOM_HIDE_THROTTLE_MS: u64 = 100;
    /// How long an idle `ActiveFocus` tick waits before checking the pointer and
    /// input again (see `HookIdleBaseline` and `hook_is_idle_for_backoff`).
    const HOOK_IDLE_BACKOFF_MS: u64 = 120;
    // `preview_stall_ms` reads a second process's monotonic tick clock through `GetTickCount64`,
    // and its answer is only ever compared against the three-second `PREVIEW_STALL_MS` bound, so
    // sampling it every 250 ms is as good as every tick and costs a fraction of the clock reads.
    const PREVIEW_STALL_CHECK_MS: u64 = 250;

    let mut cached_config = CachedHookConfig::capture_initial();
    let mut last_display_signature: Option<DisplaySignature> = None;
    // What the previous completed hover tick saw, for the idle backoff: armed when a
    // full tick reads the pointer and disarmed when another Explorer state or a pin
    // takes the loop. Its cursor point and seam input tickets are what tell an idle
    // loop apart from one with a move, click, wheel or key edge still to process.
    let mut idle_baseline = HookIdleBaseline::default();
    // What the Shell objects in hand were built against, and when they were last
    // built: a restart is what invalidates them, and a build that came out missing
    // is tried again rather than left missing for the rest of the run.
    let mut last_explorer_restarts = explorer_restart_count();
    let mut last_shell_build = Instant::now();
    // When a client that could not be bounded was last asked for again, and how long
    // the wait between two asks has grown to.
    let mut last_automation_rebind = Instant::now();
    let mut automation_rebind_interval_ms = UIA_REBIND_RETRY_MS;
    // When the probe counts were last written out, and where they go — nothing at
    // all unless `RHP_HOOK_TRACE` asked for them.
    let mut last_probe_flush = Instant::now();
    let probe_trace_path = hook_trace_path();
    // Whether the engines a preview loop that has stopped ticking was holding have
    // been ended for the stall it is in; cleared the moment it ticks again (see
    // `PREVIEW_STALL_MS`).
    let mut stalled_preview_engines_ended = false;
    let mut last_preview_stall_check: Option<Instant> = None;

    while RUNNING.load(Ordering::SeqCst) {
        if let Some(path) = probe_trace_path.as_deref() {
            flush_probe_counts(Instant::now(), &mut last_probe_flush, path);
        }

        answer_what_the_preview_side_asked();

        // A preview loop that has stopped ticking cannot end what it is holding, so
        // what it keeps warm is ended from here instead — once for the stall, and not
        // again until it ticks (see `PREVIEW_STALL_MS`). The quiet age is sampled on its
        // own slow clock: its only use is a comparison against a three-second bound.
        if last_preview_stall_check
            .is_none_or(|at| at.elapsed() >= Duration::from_millis(PREVIEW_STALL_CHECK_MS))
        {
            last_preview_stall_check = Some(Instant::now());
            let preview_quiet_ms = preview_stall_ms();
            if preview_quiet_ms >= PREVIEW_STALL_MS {
                if !stalled_preview_engines_ended {
                    stalled_preview_engines_ended = true;
                    end_engines_of_a_stalled_preview(preview_quiet_ms, probe_trace_path.as_deref());
                }
            } else {
                stalled_preview_engines_ended = false;
            }
        }
        // Explorer restarting is not something the resolver can recover from by
        // itself: the window collection it holds and the view that answered through
        // it are served by explorer.exe, and a proxy into a process that is gone
        // does not reconnect — its calls fail for good, which is what left every
        // hover after a restart with no answer at all. So the collection is built
        // again when a restart has been counted, and a collection that could not be
        // built when it was first asked for is built again on a slow retry, since
        // leaving it missing answers exactly as a dead one does.
        let explorer_restarts = explorer_restart_count();
        if explorer_restarts != last_explorer_restarts
            || (resolver.shell_windows.is_none()
                && last_shell_build.elapsed() >= Duration::from_millis(SHELL_COLLECTION_RETRY_MS))
        {
            last_explorer_restarts = explorer_restarts;
            last_shell_build = Instant::now();
            resolver.rebuild_shell();
            // Both caches are keyed by window handles, and those belonged to the
            // shell that is gone.
            clear_shell_view_probe_caches();

            // Nothing on screen is about a shell that exists any more, and the
            // windows the pointer could be over are the new shell's — which is
            // still putting them up, so the probes wait a moment before they ask.
            hide_preview();
            let now = Instant::now();
            session.reset_for_env_change(now, EXPLORER_RESTART_BACKOFF_MS, true);
            note_engine_page_drag(session.engine_page_drag);
            session.current_state = read_explorer_state();
            session.last_state_check = now;
        }

        // A resolver that never got a UI Automation client is asked for one again:
        // a client that failed once would otherwise never be asked for again, and
        // every hover after it would have no answer at all. A resolver holding a
        // client that could not be bounded is asked for a bounded one on the same
        // clock, in case the machine can produce one later.
        //
        // The ask is made less and less often. The object either can be created or
        // it cannot, and nothing about that changes between two seconds apart, so a
        // run that cannot be upgraded costs one attempt a minute rather than thirty.
        if !resolver.automation_bounded
            && last_automation_rebind.elapsed()
                >= Duration::from_millis(automation_rebind_interval_ms)
        {
            last_automation_rebind = Instant::now();
            resolver.rebuild_automation();
            automation_rebind_interval_ms =
                (automation_rebind_interval_ms * 2).min(UIA_REBIND_INTERVAL_MAX_MS);
        }

        // The pointer's answer belongs to the tick that produced it: the list under
        // a parked pointer can have moved on by the next one.
        resolver.forget_probe();

        // Nothing is hovered, so any ffplay still alive is a leftover from a
        // stop that did not take effect: kill it before it lingers on screen.
        //
        // A pin is not that. Nothing is hovered while one is up for most of its life, so this
        // sweep came round once a second and ended the sound a pinned window was playing — the
        // player is one process record (`VIDEO_PID`) and the pin's is whichever was started
        // last, so a safety net for a hover's leftovers killed the pin's own playback instead:
        // a sound that played about a second and stopped, a card whose clock went with it, and a
        // seek that began a player the next sweep ended. the pin's own published state is the whole of the guard,
        // because a pin's player is taken down with the pin (see `app::seam::PIN_UP`), and
        // the tick after that one this sweep is answering again.
        if session.last_file.is_none()
            && session.keyboard_file.is_none()
            && !session.is_keyboard_hover
            && !crate::app::seam::the_pin_is_up()
            && crate::app::seam::a_player_may_be_running()
            && last_video_process_sweep.elapsed() >= Duration::from_millis(VIDEO_PROCESS_SWEEP_MS)
        {
            last_video_process_sweep = Instant::now();
            send_preview(PreviewMessage::KillStrayPlayer);
        }

        // Re-enumerate displays only when the tray window's `WM_DISPLAYCHANGE` /
        // `WM_SETTINGCHANGE` handler (or the startup default) marked the layout dirty:
        // rebuilding what it invalidates already waits out `DISPLAY_CHANGE_BACKOFF_MS`.
        if take_display_change() {
            if let Some(display_signature) = current_display_signature() {
                if display_signature_changed(last_display_signature.as_ref(), &display_signature) {
                    last_display_signature = Some(display_signature);
                    clear_shell_view_probe_caches();
                    resolver.forget_window_views();
                    // The boxes an item was read from are the ones the display that has
                    // gone drew it in, so the item under the pointer is a question of its
                    // own now rather than an answer to be kept.
                    resolver.forget_item();
                    hide_preview();
                    session.reset_for_env_change(Instant::now(), DISPLAY_CHANGE_BACKOFF_MS, false);
                    note_engine_page_drag(session.engine_page_drag);
                } else {
                    last_display_signature = Some(display_signature);
                }
            }
        }

        let config = cached_config.current();
        // The mode gates *invocation* here and nowhere else in the machinery: a hover is raised
        // only where the mode allows one and its toggle gate is on, and the pointer file is
        // resolved for the pin key only where the mode allows a pin and its gate is on. Both
        // answers come computed from the snapshot (`AppConfig::hover_gate_allows` and
        // `pin_gate_allows`), so the hook and the viewer read one rule. Behind those two doors
        // everything runs as it always did — a standing pin is followed and a hover's film is
        // kept the way the gates as written say. `HoverPromotion` passes both doors here — a pin
        // may stand and be followed, and the pointer file is resolved — and its refusal of the
        // cold press is the viewer's to make where the press is drained
        // (`cold_pin_invocation_allowed`): the hook cannot tell a press over a live hover from
        // one over nothing, and does not try.
        let preview_enabled = config.hover_gate_allows;
        let hover_delay_ms = config.hover_delay_ms;
        let trigger_key_mode = config.trigger_key_mode;
        let same_file_rehover_delay_ms = config.same_file_rehover_delay_ms;
        let settling_delay_ms = config.settling_delay_ms;
        let prioritize_keyboard = config.prioritize_keyboard;
        let trigger_key_enabled = config.trigger_key_enabled;
        let trigger_key_affect_pin_mode = config.trigger_key_affect_pin_mode;
        let tick_ms = config.tick_ms;
        let pin_enabled = config.pin_gate_allows;

        // One question, two settings: the key either stops previews while it is
        // held, or is the only thing that lets them happen. Either way, what is left
        // to do when they are not allowed is the same as when they are turned off.
        // A key that is switched off is not asked about, and holds nothing back.
        //
        // A pin is not a hover, and the key that holds hovers back is not read while one is
        // up — up or collapsed into its bubble — unless `Affect Pin Mode` asks for it, which
        // is off where the app starts: a pinned preview is a window the user put there, and
        // its own close button is what takes it down. It is the `Hold to Disable Preview`
        // mode the setting speaks for; the reverse mode is left as it is.
        let trigger_key_muted_by_pin = trigger_key_mode == TriggerKeyMode::Disable
            && crate::app::seam::the_pin_is_up()
            && !trigger_key_affect_pin_mode;
        let trigger_key_down = trigger_key_enabled
            && !trigger_key_muted_by_pin
            // **A key typed into a document we are showing is the document's.** A trigger key spelt
            // `a` is a letter in Chromium's search box, and read here it would hold every preview and
            // end the pin the box is in (see `a_documents_window`).
            && !a_documents_window(unsafe { GetForegroundWindow() })
            && crate::shell::key_input::trigger_is_held();
        // The pin key's own latch, resynced against the poll beside the trigger read above:
        // a release lost between ticks leaves `PIN_MAIN_DOWN` standing, and every later
        // press of the pin key would read as a repeat and count nothing (see
        // `key_input::resync_pin_main_down`).
        crate::shell::key_input::resync_pin_main_down();
        // The preview shortcut's own latch, resynced beside the pin key's above: a release the
        // hook was never given would otherwise leave `TOGGLE_MAIN_DOWN` standing and every
        // later press of the shortcut read as a repeat that counts nothing (see
        // `key_input::resync_toggle_main_down`).
        crate::shell::key_input::resync_toggle_main_down();
        let previews_allowed =
            !trigger_key_enabled || trigger_key_mode.allows_previews(trigger_key_down);

        let previews_held_back = previews_are_held_back(previews_allowed, preview_enabled);
        // **The trigger key's half of "previews are off" is the pin's too, but only where the row for it asks.**
        // `Affect Pin Mode` on is the user saying that holding the key takes the pin down with the previews it
        // stops, and that answer is unchanged (see `trigger_key_affect_pin_mode`). It is not asked at all while
        // previews are switched off outright: the pin is then a window the user put there, and the key holding
        // hovers back has nothing to do with it (see `a_pin_may_stand`).
        let the_key_takes_the_pin_down = preview_enabled && !previews_allowed;
        let pin_may_stand = a_pin_may_stand(pin_enabled) && !the_key_takes_the_pin_down;

        // **A counted pin press is answered here, on every branch of the tick.** The preview loop
        // drains `PIN_PRESSES` and, where nothing on screen can be promoted, waits for the hook's
        // answer before taking the pointer's file (see `PIN_PRESS_SEQ`): the hook is what resolves
        // the file under the hand, so a press the hook has not answered is one the viewer puts back
        // rather than pins nothing with. Answering before the probe-backoff and held-back branches
        // below is what makes a press answered whichever of them the tick would take.
        //
        // A standing pin is answered without touching the pointer: the press toggles or closes the
        // pin, and the file under the pointer is no part of that. Otherwise the file is resolved
        // only when the pointer is over a listing the app answers for, so a press over another
        // program or an empty part of the desktop costs no UI Automation walk at all (see
        // `a_listing_is_previewed`), and no file is named when no pin may stand. The answer is
        // always noted and the loop woken, even where nothing was published: a press must not be
        // left outstanding for the viewer to put back for ever.
        let press_seq = crate::app::seam::pin_press_seq();
        if press_seq != crate::app::seam::pin_press_answered_seq() {
            let pin_is_up = crate::app::seam::the_pin_is_up();
            if !a_standing_pin_is_followed(pin_may_stand, pin_is_up) {
                // **A press names the row that was under the hand when it was pressed**, from the
                // snapshot the hook wrote before numbering it (see `note_a_pin_press_at`): a fast
                // scroll or mouse move between the press and this tick can neither flip the
                // keyboard/mouse choice nor swap the resolved row. A wheel that moved the list
                // after the press leaves the item memo as the only answer that still names the
                // pre-scroll row; with no scroll after the press the memo may hold a row from a
                // scroll *before* it, so it is dropped and the pressed point read afresh (see
                // `cold_pin_press_plan`).
                let snapshot = crate::app::seam::pin_press_snapshot();
                let (keyboard_last, explorer_fg, press_point, press_wheel_tick) =
                    if snapshot.has_snapshot {
                        (
                            snapshot.keyboard_last,
                            snapshot.explorer_fg,
                            snapshot.point,
                            snapshot.wheel_tick,
                        )
                    } else {
                        let pointer = read_pointer();
                        (
                            crate::app::seam::keyboard_was_the_last_action(),
                            is_foreground_explorer(),
                            pointer.map_or((0, 0), |tick| (tick.point.x, tick.point.y)),
                            crate::app::seam::wheel_ticks_seen(),
                        )
                    };
                let plan = cold_pin_press_plan(
                    keyboard_last,
                    explorer_fg,
                    press_wheel_tick,
                    crate::app::seam::wheel_ticks_seen(),
                    prioritize_keyboard,
                );
                if plan.forget_item {
                    resolver.forget_item();
                }
                let press_file = if pin_may_stand {
                    resolve_cold_pin_file(&mut resolver, plan.read, press_point)
                } else {
                    None
                };
                crate::app::seam::publish_the_pointer_file(press_file.as_deref());
            }
            crate::app::seam::note_pin_press_answered(press_seq);
            crate::app::seam::wake_preview_loop();
        }

        if let Some(until) = session.explorer_probe_backoff_until {
            if Instant::now() < until {
                idle_baseline.disarm();
                // The one thing still watched for is the cursor leaving the file
                // the preview is of: that would leave a preview describing a file
                // the pointer is no longer on, which is worse than no preview. A
                // pointer that stays is answered with what it already has.
                unsafe {
                    let mut cursor_pos = POINT::default();
                    if GetCursorPos(&mut cursor_pos).is_ok() {
                        let dpi = monitor_dpi_from_point(cursor_pos.x, cursor_pos.y);
                        let threshold = session.pointer_pause.move_threshold_px(false, dpi);

                        if (cursor_pos.x - session.last_cursor_pos.x).abs() > threshold
                            || (cursor_pos.y - session.last_cursor_pos.y).abs() > threshold
                        {
                            session.last_cursor_pos = cursor_pos;

                            if session.last_file.is_some() {
                                hide_preview();
                                session.clear_mouse_hover();
                                session.hover_start = None;
                            }
                        }
                    }
                }

                crate::app::seam::publish_pin_listing_item_focused(false);
                crate::app::seam::wait_for_the_tray(MEDIUM_SLEEP_MS);
                continue;
            }

            session.explorer_probe_backoff_until = None;
            // The pause is not a place a hover resumes from: whatever the cursor is
            // over when it ends has to be probed as something new.
            session.hover_start = Some(Instant::now());
            session.stationary_hover_probe_done = false;
            session.current_state = read_explorer_state();
            session.last_state_check = Instant::now();
        }

        if previews_held_back {
            idle_baseline.disarm();
            // The reset always runs, so its one-shot is spent even where the hide itself is
            // dropped for an owed cold pin press below: a hide not sent here is not replayed later
            // over the pin the press becomes.
            let a_preview_was_showing = session.reset_for_hold_back();
            if a_hold_back_hide_is_taken(
                a_preview_was_showing,
                a_cold_pin_promotion_is_owed(),
                a_pin_press_is_undrained(),
            ) {
                hide_preview();
            }
            note_engine_page_drag(session.engine_page_drag);
            // **A pin is not a hover, so a setting about hovers is not the pin's end.** `Pin Mode →
            // Enable` is what says whether a pin may stand, with the trigger key's own row beside it: a pin
            // the user put up comes down on its own close button, on the pin gate closing (the mode, or
            // the toggle key under it), on the key the
            // row asks for, or on its media going away. `Enable Preview` says that nothing may be *raised*
            // here, which is why the pin stays (see `request_pin_end`).
            let pin_is_up = crate::app::seam::the_pin_is_up();
            if !pin_may_stand && pin_is_up {
                request_pin_end();
            }
            // **Explorer's state is re-read on the ladder's own clock here too.** This is what keeps
            // the sleep below paced by the window the user is actually in while previews are held
            // back: without it the state stopped moving while `Pin Mode Only` or `Enable Preview`
            // off sat in this branch.
            let (_, state_recheck_ms) = explorer_pace(session.current_state, tick_ms);
            if session.last_state_check.elapsed() > Duration::from_millis(state_recheck_ms) {
                let was = session.current_state;
                session.current_state = read_explorer_state();
                session.last_state_check = Instant::now();
                if session.current_state == ExplorerState::HiddenByForeground
                    && was != session.current_state
                {
                    note_the_window_that_hides_the_shell();
                }
            }
            // **A standing pin is followed on a held-back tick too, so this tick falls through to
            // the pin's own below rather than ending here.** The pin-up tick is the only place
            // `Update Preview` follows a pick (a click, the keyboard, the listing's selection, a
            // bubble's held pick), the only place an outside press puts the pin's menu away, and
            // the only place the press bits a click is known by are spent: ending the tick here
            // left a pin that may stand standing and deaf in exactly the run its cold take-up was
            // built for, `Enable Preview` off. A pin that may not stand is being ended above and
            // is followed nowhere; a pin that is not up has no tick to fall through to (see
            // `a_standing_pin_is_followed`).
            if !a_standing_pin_is_followed(pin_may_stand, pin_is_up) {
                // **A pin that went down while previews are held back also starts the next pin
                // fresh.** This early continue skips the reset below the pin branch, so without it
                // a new pin would inherit `arrived` and the listing's baseline from the pin before
                // it (see `PinUpdateWatch::note_shown`).
                if was_in_pin_tick {
                    was_in_pin_tick = false;
                    pin_update_was_enabled = false;
                    pin_watch = PinUpdateWatch::default();
                    drain_focus_move_press_bits();
                    focus_move_poll.invalidate();
                    keyboard_poll.invalidate();
                    pinned_path_reader.invalidate();
                }
                // **A pin closed under held-back previews is drained here rather than left latched.**
                // The hover machinery is reset on every held-back tick already (see
                // `reset_for_hold_back`), so there is nothing for `reset_for_pin_resume` to clear; a
                // flag left standing would instead apply that resume — a handed-off one included —
                // to whatever the pointer is on when previews are switched back on.
                if take_pin_resumed() {
                    let _ = take_pin_handed_off();
                }
                // **No previews is no reason to poll for a press.** The pointer file is resolved by
                // the responder above on the press itself, and the wait below is the Explorer
                // state's pace floored at the long sleep: a press counts and wakes this loop through
                // `note_a_pin_press` (see `wake_tray`), and a config change wakes it too, so a
                // held-back run costs one window-state look per long sleep rather than a pointer
                // resolution every tick.
                crate::app::seam::publish_pin_listing_item_focused(false);
                crate::app::seam::wait_for_the_tray(held_back_sleep_ms(
                    session.current_state,
                    tick_ms,
                ));
                continue;
            }
            // Followed: fall through to the pin's own tick below, which waits its tick at its end.
        }

        // A pin that has just been closed is a pointer that is on something new. The file the
        // pin was of is not a hover this hook has already answered, so none of what a hover
        // leaves behind — the file it was last about, the latch that holds a re-hover of one
        // back, the gate a folder change raises — may be read as still applying to it: a
        // preview of whatever the pointer is on now is due the moment the pin is gone.
        if take_pin_resumed() {
            let handed_off = take_pin_handed_off();
            let cursor_pos = if handed_off {
                let mut pos = POINT::default();
                unsafe { GetCursorPos(&mut pos) }.is_ok().then_some(pos)
            } else {
                None
            };
            session.reset_for_pin_resume(handed_off, cursor_pos);
            note_engine_page_drag(session.engine_page_drag);
        }

        // A pinned preview is the whole of what this app is showing, and the pin's own promise is
        // that the hover machinery is quiet behind it. The loop stays here, at the tick's own pace,
        // rather than sleeping deeply, and what is not quiet behind it is the pin's own following
        // where `Pin Mode … Update Preview` asks for it (see `PinUpdateWatch`).
        // A pin that is up is the only thing that reads the foreground below, so a pin that is not up
        // says so here: the tick the next one comes up on asks its baseline rather than comparing
        // against a window nothing has looked at since (see `pin_front::PinFront`).
        let pin_up = crate::app::seam::the_pin_is_up();
        if !pin_up {
            pin_front.pin_is_down();
            crate::app::seam::publish_pin_listing_item_focused(false);
        }

        if pin_up {
            idle_baseline.disarm();
            // While a pin is up the hover machinery is quiet, so a wheel scroll behind it is not
            // replayed as a stale `wheel_scroll` on the first hover tick after the pin closes: keep
            // the consumed tick level with the run's count while pinned.
            session.consumed_wheel_ticks = wheel_input::wheel_tick_count();
            session.clear_engine_page_drag();
            note_engine_page_drag(session.engine_page_drag);

            // The tick's one reading of the pointer, taken at the tick's
            // opening and before the input pass reads the press bits: every
            // question this tick asks about the pointer — including which
            // window a press landed on — is a question about that one
            // reading, the same discipline the tick below takes (see
            // `PointerTick`). A press's window is judged from the reading
            // the tick opened with, and never from one made after the pass
            // has run: the first press on a window is the press that
            // activates it, and what the pointer stands on can settle
            // differently between the two readings.
            let pointer = read_pointer();

            // The state is read here too, on the clock the ladder keeps it on, so the one thing
            // this branch does not ask about is not left to go stale behind the pin: the loop's
            // record for the engines' idle timer comes from the window the user is actually in.
            let (_, state_recheck_ms) = explorer_pace(session.current_state, tick_ms);
            if session.last_state_check.elapsed() > Duration::from_millis(state_recheck_ms) {
                session.current_state = read_explorer_state();
                session.last_state_check = Instant::now();
            }

            // The item and view caches are frozen while a pin is up, and a pin that has just taken
            // the focus, or just given it back, is exactly when the user is about to pick: both go
            // on the transition itself rather than on a timer. This drop cannot cover a click,
            // which is read a tick before the shell has caught up with it (see
            // `PinUpdateWatch::follow`).
            //
            // **The pin is not put behind from here any more, and it never could be.** A press inside the
            // window that is already active — the tree, the rows, the gap between them, the toolbar, which
            // is the whole of what a listing is made of — moves no foreground: the frame stays the
            // foreground window and only a child's focus moves. So every road that lowered the pin on
            // "Explorer has come to the front" was waiting for a transition that press cannot make, which
            // is the three attempts this replaces. The lowering is asked for on the press itself, by the
            // mouse hook of the process that holds the window (see `window_state::a_press_puts_us_behind`).
            let explorer_fg = is_foreground_explorer();
            let front = pin_front.read(explorer_fg);
            if front.changed {
                resolver.forget_item();
                resolver.forget_window_views();
            }

            let update = config.pin_update_enabled;
            let on_hover = pin_update_follows_hover(config.pin_update_on_hover, preview_enabled);
            // The mouse buttons are the one part of a pinned tick's input read every tick, whatever
            // `Update Preview` says: the press bits they carry are spent by this pass, and the left
            // button's state is published for the pin's own press handling (see
            // `pinned_mouse_buttons`). `clicked` comes from the mouse hook's click event, not from
            // the polled press bits: an old press bit from before the pin opened is never a click
            // of this pin, and a click followed by a fast scroll still resolves the row it clicked.
            let mouse = pinned_mouse_buttons();
            let clicked = if was_in_pin_tick {
                let ticket = crate::app::seam::click_ticket();
                if ticket != seen_click_ticket {
                    seen_click_ticket = ticket;
                    crate::app::seam::click_outside_ours()
                } else {
                    false
                }
            } else {
                // The first pinned tick discards every click from before the pin opened: baseline
                // the event ticket and drop the polled press bit `mouse_buttons` has just drained
                // (`mouse.picked`), which may be a click from long before.
                let _ = mouse.picked;
                seen_click_ticket = crate::app::seam::click_ticket();
                false
            };
            // A click tick resolves at the click event's own point, not wherever the pointer has
            // travelled since: a fast scroll or hand move after the click cannot swap the row
            // that was clicked (see `app::seam::click_point`).
            let click_pointer = clicked.then(|| {
                let (x, y) = crate::app::seam::click_point();
                PointerTick::of(POINT { x, y })
            });
            let pointer = click_pointer.as_ref().or(pointer.as_ref()).copied();
            let mut focus_move = FocusMoveInput {
                clicked,
                ..Default::default()
            };

            // A press the pin's own window cannot see — it is `WS_EX_NOACTIVATE` and holds no
            // capture, so a hand on another app's window, the tray, or the pin's own bubble never
            // reaches its procedure — is the one thing answered from here: the card's menu, where
            // it is up, is put away by the preview loop on the tick this ask is taken (see
            // `request_pin_menu_dismiss`). Nothing else about the pin is touched, and a press on
            // the pin window itself is not published (see `pin_menu_dismiss_ask`).
            let published = pin_menu_dismiss_ask(focus_move.clicked, pointer.as_ref());
            if published {
                request_pin_menu_dismiss();
            }

            // The publication as the press that was read says it: the press,
            // the window the tick's one reading named, and the verdict that
            // reading produced. A press that was read but not published is
            // the one that says which of the three was wrong — the probe
            // counters cannot (see `note_pin_click!`).
            if focus_move.clicked {
                note_pin_click!(
                    "DISMISS press {}  win {}  published {}",
                    focus_move.clicked as u8,
                    pointer.map_or_else(
                        || "none".to_string(),
                        |tick| { window_class_of(tick.window) }
                    ),
                    published as u8,
                );
            }

            // What the loop itself saw on a pinned tick, before anything is decided about it: a
            // press that never reaches this line was spent before the hook read it, which no
            // reading of anything downstream can say.
            if focus_move.clicked {
                note_pin_click!(
                    "LOOP press  fg {}  update {}  on_hover {}",
                    explorer_fg as u8,
                    update as u8,
                    on_hover as u8,
                );
            }

            if update {
                if !pin_update_was_enabled {
                    // `Update Preview` was off on the previous pinned tick, so the keyboard and
                    // mouse-navigation press bits have not been read since: spend them once and
                    // forget the cached held state before the gated poll resumes, or a key pressed
                    // while static would arrive as a fresh press on this tick.
                    drain_focus_move_press_bits();
                    focus_move_poll.invalidate();
                }
                let (walked_by_key, moved_keyboard) = focus_move_poll.read_or_reuse(
                    Instant::now(),
                    crate::shell::key_input::keyboard_edge_seq(),
                    focus_move_keyboard_input,
                );
                focus_move.walked_by_key = walked_by_key;
                focus_move.moved_otherwise =
                    moved_keyboard || is_mouse_navigation_button_detected();

                pinned_path_reader.refresh();
                // The hover's own delay, and the settling it must outlast as well.
                let delay = hover_delay_ms.max(settling_delay_ms);
                pin_watch.follow(
                    &mut resolver,
                    pointer.as_ref(),
                    on_hover,
                    delay,
                    &mut session.last_keyboard_focus_probe,
                    focus_move,
                    explorer_fg,
                    pinned_path_reader.current(),
                );
                // What tells `Pin Mode → Shortcuts → In-Focus Only` whether the pin is following an
                // item focused in the listing in front, rather than the listing's chrome or an
                // empty view: published every pinned tick, false everywhere else.
                crate::app::seam::publish_pin_listing_item_focused(
                    pin_watch.listing_item_focused(),
                );
            } else {
                // A pin that follows nothing watches nothing, so that a setting switched back on
                // begins from what the pin is showing rather than from what the pointer was doing
                // while it was off. `Update Preview` off skips the keyboard/modifier/xbutton reads
                // altogether; the mouse buttons above were still read and published.
                pin_watch = PinUpdateWatch::default();
                focus_move_poll.invalidate();
                crate::app::seam::publish_pin_listing_item_focused(false);
            }
            pin_update_was_enabled = update;
            was_in_pin_tick = true;

            crate::app::seam::wait_for_the_tray(tick_ms);
            continue;
        }

        if was_in_pin_tick {
            // A pin has just gone down and the loop is back on the hover side: the pinned poll read
            // none of the keyboard or mouse-navigation keys while the pin was static, and the
            // ActiveFocus poll has not read them since before the pin. Spend their standing press
            // bits once and forget both caches, so a key pressed behind the pin cannot arrive as a
            // fresh press on this tick (see `drain_focus_move_press_bits`).
            was_in_pin_tick = false;
            pin_update_was_enabled = false;
            // A new pin begins its watch from nothing rather than inheriting `arrived` and the
            // listing's baseline from the pin that just went down (see `PinUpdateWatch::note_shown`).
            pin_watch = PinUpdateWatch::default();
            drain_focus_move_press_bits();
            focus_move_poll.invalidate();
            keyboard_poll.invalidate();
            pinned_path_reader.invalidate();
        }

        let hover_delay = Duration::from_millis(hover_delay_ms);
        let settling_delay = Duration::from_millis(settling_delay_ms);

        let active_is_custom_for_state = !session.is_keyboard_hover()
            && session
                .last_file
                .as_deref()
                .is_some_and(|path| cached_config.is_custom_preview(path));
        let custom_settling_for_state =
            active_is_custom_for_state && cursor_preview_hover().custom_settling;
        let custom_settling_on_item = if custom_settling_for_state {
            let mut pos = POINT::default();
            if unsafe { GetCursorPos(&mut pos) }.is_ok() {
                let dpi = monitor_dpi_from_point(pos.x, pos.y);
                let threshold = session.pointer_pause.move_threshold_px(false, dpi);
                session.hover_item_box.map_or_else(
                    || {
                        (pos.x - session.last_cursor_pos.x).abs() <= threshold
                            && (pos.y - session.last_cursor_pos.y).abs() <= threshold
                    },
                    |b| point_in_box(pos, b),
                )
            } else {
                false
            }
        } else {
            false
        };

        // Determine sleep duration and whether to recheck state based on current state
        let (sleep_ms, mut state_recheck_ms) = explorer_pace(session.current_state, tick_ms);
        if active_is_custom_for_state {
            state_recheck_ms = state_recheck_ms.min(CUSTOM_GUARD_RECHECK_MS);
        }

        // Periodically re-evaluate the state
        if session.last_state_check.elapsed() > Duration::from_millis(state_recheck_ms) {
            let was = session.current_state;
            session.current_state = read_explorer_state();
            session.last_state_check = Instant::now();
            // **The one line a run needs when the previews stop with the pointer over a listing**,
            // written on the transition into the state rather than on every recheck of it: what it
            // says about a window is a fact of that moment, and a state re-read every two seconds
            // would bury the transition in repetitions of itself (see `RHP_PIN_TRACE`).
            if session.current_state == ExplorerState::HiddenByForeground
                && was != session.current_state
            {
                note_the_window_that_hides_the_shell();
            }
        }

        if session.current_state != ExplorerState::ActiveFocus {
            idle_baseline.disarm();
        }

        // If Explorer is not accessible, hide preview and sleep
        match session.current_state {
            ExplorerState::NoExplorerWindows | ExplorerState::AllMinimized => {
                if active_is_custom_for_state {
                    let mut pos = POINT::default();
                    let cursor_tuple = if unsafe { GetCursorPos(&mut pos) }.is_ok() {
                        (pos.x, pos.y)
                    } else {
                        (session.last_cursor_pos.x, session.last_cursor_pos.y)
                    };
                    if let Some(file) = session.last_file.clone() {
                        session.block_custom_preview(file, cursor_tuple);
                    }
                    session.last_orphan_custom_hide = Some(Instant::now());
                }
                if session.reset_for_focus_loss() {
                    hide_preview();
                }
                note_engine_page_drag(session.engine_page_drag);
                crate::app::seam::wait_for_the_tray(sleep_ms);
                continue;
            }
            ExplorerState::HiddenByForeground => {
                if custom_settling_on_item {
                    crate::app::seam::wait_for_the_tray(tick_ms);
                    continue;
                }
                if active_is_custom_for_state {
                    let mut pos = POINT::default();
                    let cursor_tuple = if unsafe { GetCursorPos(&mut pos) }.is_ok() {
                        (pos.x, pos.y)
                    } else {
                        (session.last_cursor_pos.x, session.last_cursor_pos.y)
                    };
                    if let Some(file) = session.last_file.clone() {
                        session.block_custom_preview(file, cursor_tuple);
                    }
                    session.last_orphan_custom_hide = Some(Instant::now());
                }
                if session.reset_for_focus_loss() {
                    hide_preview();
                }
                note_engine_page_drag(session.engine_page_drag);
                crate::app::seam::wait_for_the_tray(sleep_ms);
                continue;
            }
            ExplorerState::VisibleNotFocused => {
                // Explorer is visible but not focused - do a quick cursor check
                // Only activate full polling if cursor is actually over Explorer.
                // A pointer that a preview is holding is not evidence that the
                // user has left: the preview is on top of Explorer, so the check
                // below cannot see Explorer under it.
                //
                // Both questions are about the pointer as it is, and both are asked of
                // one reading of it: what is under the pointer is one window, and a
                // preview holding the pointer is one point in one region (see
                // `PointerTick`).
                let pointer = read_pointer();
                let over_explorer =
                    pointer.is_some_and(|pointer| is_cursor_over_explorer_full(pointer.window));
                let holds_pointer = pointer
                    .is_some_and(|pointer| preview_pointer_hold(pointer.point.x, pointer.point.y));

                if !over_explorer && !holds_pointer {
                    if custom_settling_on_item {
                        crate::app::seam::wait_for_the_tray(tick_ms);
                        continue;
                    }
                    if active_is_custom_for_state {
                        let cursor_tuple = pointer
                            .map(|p| (p.point.x, p.point.y))
                            .unwrap_or((session.last_cursor_pos.x, session.last_cursor_pos.y));
                        if let Some(file) = session.last_file.clone() {
                            session.block_custom_preview(file, cursor_tuple);
                        }
                        session.last_orphan_custom_hide = Some(Instant::now());
                    }
                    if session.reset_for_focus_loss() {
                        hide_preview();
                    }
                    note_engine_page_drag(session.engine_page_drag);
                    crate::app::seam::wait_for_the_tray(sleep_ms);
                    continue;
                }
                // Cursor is over Explorer, switch to active state
                session.current_state = ExplorerState::ActiveFocus;
            }
            ExplorerState::ActiveFocus => {
                // Continue with active polling below
            }
        }

        // Explorer is active — use the configured tick, or back off to the idle cadence
        // when nothing is shown and no input edge is waiting. The idle path skips
        // `PointerTick::of` (a DPI lookup and a desktop hit test) and the hover tick,
        // sleeping `HOOK_IDLE_BACKOFF_MS` instead of `tick_ms`; a mouse or keyboard hook
        // clears `HOOK_IDLE_BACKED_OFF` and wakes the tray event on the first edge.
        let mut woke_from_idle = false;
        if session.current_state == ExplorerState::ActiveFocus
            && idle_baseline.armed
            && hook_is_idle_for_backoff(
                &session,
                pin_up,
                hover_delay,
                settling_delay,
                cursor_preview_hover(),
                preview_screen_rect(),
            )
            && !idle_baseline.pointer_buttons_down
            && !idle_baseline.inputs_changed()
        {
            let mut cursor_pos = POINT::default();
            if unsafe { GetCursorPos(&mut cursor_pos) }.is_ok()
                && idle_baseline.matches_cursor(cursor_pos)
            {
                crate::app::seam::set_hook_idle_backed_off(true);
                // Re-check after publishing the flag: an edge the hook handled just
                // before this store could not clear a flag that was not set yet.
                let mut armed_pos = POINT::default();
                let edge_after_arming = idle_baseline.inputs_changed()
                    || unsafe { GetCursorPos(&mut armed_pos) }.is_err()
                    || !idle_baseline.matches_cursor(armed_pos)
                    || !crate::app::seam::the_hook_is_idle_backed_off();
                if !edge_after_arming {
                    crate::app::seam::wait_for_the_tray(HOOK_IDLE_BACKOFF_MS);
                }
                let still_backed_off = crate::app::seam::clear_hook_idle_backed_off();
                let mut after_pos = POINT::default();
                let cursor_still = unsafe { GetCursorPos(&mut after_pos) }.is_ok()
                    && idle_baseline.matches_cursor(after_pos);
                if !edge_after_arming
                    && still_backed_off
                    && !idle_baseline.inputs_changed()
                    && cursor_still
                {
                    continue;
                }
                woke_from_idle = true;
            }
        }
        if !woke_from_idle {
            crate::app::seam::wait_for_the_tray(tick_ms);
        }

        unsafe {
            // Get cursor position, as the tick's one reading of the pointer: everything
            // this tick asks about it — where it is, the scale of the display it is on, and
            // the window under it — is a question about one instant, and it is read here
            // rather than again by each caller (see `PointerTick`).
            let mut cursor_pos = POINT::default();
            if GetCursorPos(&mut cursor_pos).is_err() {
                continue;
            }
            idle_baseline.arm(cursor_pos);
            let pointer = PointerTick::of(cursor_pos);

            // Whether the pointer is on a preview that holds it: a text preview the
            // user can read or select from — on the preview, or inside the margin
            // around it, which covers the gap it crosses on its way from the file it
            // belongs to — or the spinner a page is being rendered behind, which the
            // pointer reaches only by drifting into its box, and which has no page
            // yet to hand the pointer back to. While that holds, what is on screen
            // is what the user is waiting on rather than something in the way, so it
            // is not dismissed, and the file under the pointer is not resolved, so
            // it cannot be replaced by whatever it covers.
            //
            // Read once here because more than one path in this loop asks: the
            // dismissal below, the hover resolver, the mouse hover delay, and the
            // "Explorer is visible but not focused" branch, where a pointer that
            // is not over Explorer is not a reason to close a preview either.
            let loop_now = Instant::now();

            // The buttons, read before the hold below rather than beside the rest of the
            // key state further down, because what the page rule below reads depends on them
            // and the press bit a click is known by can only be taken once. The two are
            // disjoint sets of keys, so reading the mouse before the keyboard is the same
            // reading whichever order it happens in.
            let MouseButtons {
                active: mouse_button_input,
                pressed: mouse_button_press,
                ..
            } = mouse_buttons();
            idle_baseline.note_pointer_buttons(mouse_button_input);

            // A drag that began on a page the engine is drawing, which is the page's own and
            // has to be held through the hand leaving it: an orbit carries the pointer well
            // outside the rectangle the page was drawn in, and a preview taken down there is a
            // page the user was working on, gone. It is armed by a press inside the engine's
            // own rectangle and stands until a tick finds no button down at all, which is the
            // only reading that says the hand has let go — a drag begun on the listing rather
            // than on the page never arms it, and so never holds a preview the page is not
            // responsible for. Noted before the hold is read, so the tick that begins a drag
            // is the tick the page is already being held by.
            if mouse_button_press {
                // Armed only where the page rule can read it: a page that runs is the one a drag is held
                // through, and both halves of that are the preview side's, published once a tick (see
                // `crate::app::seam::ENGINE_PAGE_RUNS`).
                session.engine_page_drag = crate::app::seam::the_engine_page_runs()
                    && crate::app::seam::preview_screen_rect()
                        .is_some_and(|rect| point_in_box(cursor_pos, rect));
            } else if !mouse_button_input {
                session.engine_page_drag = false;
            }
            note_engine_page_drag(session.engine_page_drag);

            // Read straight from the published region, with nothing held over from
            // the last tick: the moment the pointer is out of it, the preview is
            // treated the way it was before the pointer ever touched it.
            let pointer_hold = preview_pointer_hold(cursor_pos.x, cursor_pos.y);

            let move_threshold = session.pointer_pause.move_threshold_px(
                session.is_keyboard_hover || session.keyboard_screen_owner,
                pointer.dpi,
            );
            // How far the hand has come is one reading of "the mouse has moved", and
            // the file the preview on screen is about is another: a pointer that has
            // left that item has moved whatever the threshold says, and the two are
            // taken together so a row crossed under the threshold cannot leave the
            // preview of the file that was left behind (see
            // `pointer_moved_off_the_hovered_item`). The box is only asked about
            // while a preview is up, which is when it means anything at all.
            let moved = (cursor_pos.x - session.last_cursor_pos.x).abs() > move_threshold
                || (cursor_pos.y - session.last_cursor_pos.y).abs() > move_threshold
                || pointer_moved_off_the_hovered_item(
                    session.last_file.is_some(),
                    pointer_hold,
                    pointer_item_holds(cursor_pos.x, cursor_pos.y),
                );
            // Read the navigation keys first: GetAsyncKeyState's "pressed since
            // the previous call" bit goes away with the first read of a key in
            // an iteration, and that fresh press is what a folder change has to
            // tell apart from a held key. The keys a shortcut is made of are read
            // with them, once, for the same reason (see `navigation_input`).
            //
            // The keyboard reads go through the edge gate: a fresh poll runs only when the hook
            // has seen a keyboard edge since the last one or the 200 ms fallback resync elapsed;
            // on the ticks between, the held booleans are reused and no press is reported (see
            // `KeyboardPollCache`). The mouse navigation buttons are read every tick because the
            // low-level mouse hook lives in the viewer process in two-process mode.
            let poll = keyboard_poll.read_or_reuse(
                loop_now,
                crate::shell::key_input::keyboard_edge_seq(),
                || (navigation_input(), activation_key_input_state()),
            );
            let keyboard_navigation_active = poll.active;
            let keyboard_navigation_press = poll.pressed;
            let explorer_navigation_shortcut_input = poll.shortcut;
            let keyboard_navigation_input =
                explorer_navigation_shortcut_input || keyboard_navigation_active;
            let mouse_navigation_input = is_mouse_navigation_button_detected();
            idle_baseline.note_pointer_buttons(mouse_button_input || mouse_navigation_input);
            let activation_key_input = poll.activation_active;
            let activation_key_press = poll.activation_pressed;

            // A wheel tick only counts while the wheel is driving Explorer: the
            // pointer is over it, or over a keyboard preview that covers the
            // pointer while Explorer still receives the wheel. The counter is
            // always consumed so a tick seen over something else cannot be
            // replayed.
            let wheel_ticks = wheel_input::wheel_tick_count();
            let wheel_tick = wheel_ticks != session.consumed_wheel_ticks;
            if wheel_tick {
                session.consumed_wheel_ticks = wheel_ticks;
            }
            let keyboard_owns_pointer =
                session.is_keyboard_hover || session.pointer_pause.freezes_pointer();
            let wheel_scroll = wheel_tick
                && (is_cursor_over_explorer_full(pointer.window)
                    || (keyboard_owns_pointer && cursor_preview_hover().any()));
            if wheel_scroll {
                if std::env::var_os("RHP_SEAM_TRACE").is_some() {
                    eprintln!("seam: wheel re-hover: asking the item under the pointer again");
                }
                session.scroll_since_move = true;
                // The list moves under a parked cursor, so the file under the pointer
                // is a new question: the probe latch is reopened and the hover clock
                // restarted, or a pointer that never moves would never be asked about
                // the file that scrolled under it. The item an answer was read from goes
                // with it: the pointer has not moved, and what it is on has.
                session.stationary_hover_probe_done = false;
                resolver.forget_item();
                session.hover_start = Some(loop_now);

                if keyboard_owns_pointer {
                    // The wheel is the mouse taking over from the keyboard: close
                    // the keyboard preview, release the pointer, and end the
                    // recent-keyboard-input window so the keyboard cannot
                    // re-establish its preview while the wheel is driving. The file
                    // the keyboard showed is not latched, so the mouse may preview
                    // it again where the cursor ends up.
                    hide_preview();
                    session.clear_keyboard_hover();
                    session.hover_item_box = None;
                    session.pointer_pause.clear();
                    session.keyboard_screen_owner = false;
                    session.last_focused_key = None;
                    session.last_focused_frame = None;
                    session.allow_keyboard_preview_on_first_observation = true;
                    session.last_keyboard_navigation_input_at = None;
                } else if prioritize_keyboard && session.keyboard_screen_owner {
                    // A keyboard turn with no preview of its own to close ends the
                    // same way, where `Prioritize Keyboard` is what was holding the
                    // pointer back: the wheel is the pointer taking the screen back, so
                    // the item the scroll brings under it is previewed like any
                    // other. Nothing of the keyboard's is on screen, so nothing is
                    // taken down with it — and the recent-keyboard-input window ends
                    // with the turn, or the focus probe could put a keyboard preview
                    // over the item the wheel has just placed under the pointer.
                    session.keyboard_screen_owner = false;
                    session.last_keyboard_navigation_input_at = None;
                }
            }

            if moved
                || keyboard_navigation_input
                || mouse_navigation_input
                || mouse_button_input
                || activation_key_input
                || wheel_scroll
            {
                session.last_user_input_at = Some(loop_now);
            }
            if keyboard_navigation_input {
                session.last_keyboard_navigation_input_at = Some(loop_now);
            }
            if keyboard_navigation_press {
                session.keyboard_navigation_press_seq =
                    session.keyboard_navigation_press_seq.wrapping_add(1);
                // The item a fresh press selects is the user's own choice, so it
                // must not be swallowed as a fresh baseline, even while no
                // baseline is stored (folder change, mouse move, startup).
                session.allow_keyboard_preview_on_first_observation = true;
                session.last_focused_frame = None;
                // The press is also the keyboard taking the screen: the pointer
                // stays parked, and nothing it sits on previews, until it takes
                // its turn back with a move or the wheel.
                session.keyboard_screen_owner = true;
            }
            if mouse_button_press || activation_key_press || keyboard_navigation_press {
                session.last_navigation_trigger_at = Some(loop_now);
                // A press is the list being acted on, and what a press can do to a view is
                // move what is under a parked pointer: a click on a column header sorts
                // it. The item an answer was read from is dropped with it.
                resolver.forget_item();
            }

            // Enter opens the item the keyboard is on, so the view is about to change under
            // whatever is on screen the way it changes under a Backspace: the hover goes
            // with the press rather than waiting for the folder probe to notice, which is
            // what used to leave a preview of the file that was being hovered over an empty
            // folder with nothing left to take it down. The folder-change gate below is
            // left to arm itself, so the item that lands under a parked cursor still
            // previews in the new listing without a move: an Enter that opened a folder is
            // navigation, not a reason to hold the pointer off the listing it opened.
            if activation_key_press {
                if session.reset_for_activation_key() {
                    hide_preview();
                }
                resolver.forget_item();
            }

            // A click is the pointer acting on the view, and the one press that can change
            // the folder without the pointer having moved: the address bar's breadcrumbs are
            // clicked where the pointer already is. A keyboard preview cannot be told about
            // that by the folder probe — that probe is the pointer's own and is skipped for
            // as long as a keyboard preview is up — so the press ends the keyboard's turn
            // itself: what is on screen goes, and the new listing is read as the place it is
            // rather than as the listing the preview belongs to. A press on the preview is
            // not this: a text frame is clicked to read it, not to leave it.
            if mouse_button_press
                && (session.is_keyboard_hover || session.keyboard_file.is_some())
                && !pointer_hold
                && !cursor_preview_hover().any()
            {
                hide_preview();
                session.clear_keyboard_hover();
                session.hover_item_box = None;
                session.pointer_pause.clear();
            }

            if explorer_navigation_shortcut_input || mouse_navigation_input {
                if session.reset_for_history_nav(loop_now, cursor_pos) {
                    hide_preview();
                }
                note_engine_page_drag(session.engine_page_drag);
                resolver.forget_item();
                continue;
            }

            // A keyboard preview is placed next to the focused item, which can put
            // it right over the parked cursor. Decide from the preview's own box
            // whether the pointer is under it, and freeze every pointer-driven
            // trigger until the mouse is moved on purpose.
            if session.pointer_pause.is_watching() {
                session
                    .pointer_pause
                    .evaluate_box(cursor_pos, preview_screen_rect());
            }

            // Close as soon as the cursor touches the preview window. Keep
            // suppressing preview until the cursor leaves so a delayed spinner
            // or background load result cannot resurrect a stuck preview under
            // the pointer. Keyboard previews own the screen: they may cover the
            // parked cursor and are never dismissed by it. A page that runs is
            // the third exception and is not answered here at all: it holds the
            // pointer through its own rectangle, and a preview a hold covers is
            // never one this closes.
            //
            // What the pointer can touch is three surfaces, and they are not the same window:
            // this app's own layered preview, the player's window a video is played in, and
            // — for a document or a specimen, or a page that runs — the engine's window,
            // which is asked for by its own handle because a document drawn by a browser
            // is still a preview of this app's (see `cursor_preview_hover`).
            let active_is_custom = !session.is_keyboard_hover()
                && session
                    .last_file
                    .as_deref()
                    .is_some_and(|path| cached_config.is_custom_preview(path));
            let pointer_frozen =
                session.is_keyboard_hover() || session.pointer_pause.freezes_pointer();
            let raw_hover = if !pointer_frozen {
                cursor_preview_hover()
            } else {
                PreviewCursorHover::NONE
            };
            let custom_now_active = raw_hover.custom || raw_hover.custom_active;
            if session.was_custom_preview_active && !custom_now_active {
                session.was_custom_preview_active = false;
                if session.custom_preview_blocked_file.is_some() {
                    session.stationary_hover_probe_done = false;
                }
            } else if custom_now_active {
                session.was_custom_preview_active = true;
            }

            let preview_hover = if should_probe_preview_hover(
                pointer_frozen,
                session.last_file.is_some(),
                session.suppress_preview_until_cursor_leaves_preview,
            ) || (!pointer_frozen
                && (active_is_custom
                    || (!session.is_keyboard_hover()
                        && (session.custom_preview_blocked_file.is_some() || raw_hover.custom))))
            {
                raw_hover
            } else {
                PreviewCursorHover::NONE
            };
            let over_image_preview = preview_hover.image;
            let over_engine_preview = preview_hover.engine;
            let over_video_preview = preview_hover.video;
            let over_custom_preview = preview_hover.custom && !session.is_keyboard_hover();
            let over_any_preview = preview_hover.any();

            // A preview that holds the pointer is the exception to that rule: while
            // it does, the preview is kept — see `pointer_hold` above for what
            // holding it covers. A preview the pointer cannot work with keeps the
            // old behaviour, which is to close as soon as it is touched.
            let guard_active = session
                .video_hover_guard_until
                .map(|until| Instant::now() < until)
                .unwrap_or(false);
            let should_dismiss_for_preview_hover = ((over_image_preview || over_engine_preview)
                && !pointer_hold)
                || (over_video_preview && !guard_active)
                || over_custom_preview;

            if should_dismiss_for_preview_hover
                || (session.suppress_preview_until_cursor_leaves_preview && over_any_preview)
            {
                if over_custom_preview {
                    if let Some(file) = session
                        .last_file
                        .clone()
                        .filter(|f| cached_config.is_custom_preview(f))
                    {
                        session.block_custom_preview(file, (cursor_pos.x, cursor_pos.y));
                    } else {
                        session.custom_preview_dismissed_pos = Some((cursor_pos.x, cursor_pos.y));
                    }
                    session.last_orphan_custom_hide = Some(Instant::now());
                }
                session.reset_for_preview_hover_dismiss(Instant::now());
                hide_preview();
                continue;
            }

            if session.suppress_preview_until_cursor_leaves_preview {
                session.suppress_preview_until_cursor_leaves_preview = false;
                session.stationary_hover_probe_done = false;
                session.hover_start = Some(Instant::now());
                session.last_cursor_pos = cursor_pos;
                continue;
            }

            // Orphan safety net: no custom preview .exe may remain alive when nothing is hovered.
            if raw_hover.custom_active
                && !raw_hover.custom
                && session.last_file.is_none()
                && session.keyboard_file.is_none()
                && !session.is_keyboard_hover()
                && !crate::app::seam::the_pin_is_up()
                && session.last_orphan_custom_hide.is_none_or(|t| {
                    t.elapsed() >= Duration::from_millis(ORPHAN_CUSTOM_HIDE_THROTTLE_MS)
                })
            {
                session.last_orphan_custom_hide = Some(Instant::now());
                hide_preview();
            }

            // Detect folder/navigation changes and suspend preview until user input.
            // Probe at active-poll cadence only while a preview is visible; idle
            // polling keeps the slower cadence to avoid extra COM work. A click,
            // Enter or navigation key press takes that place for a moment: the
            // folder it opens has to be recognized before the user's next key
            // press, which otherwise lands in the folder-change gate below. While
            // the keyboard drives, this cursor-based probe stays off: it resolves
            // the window under the pointer, which is the keyboard preview itself.
            let preview_active = session.has_active_preview();
            let navigation_trigger_active = recent_elapsed_within(
                session.last_navigation_trigger_at.map(|at| at.elapsed()),
                FOLDER_PROBE_TRIGGER_MS,
            );
            if session.last_folder_probe.elapsed()
                >= Duration::from_millis(if navigation_trigger_active {
                    FOLDER_PROBE_MS
                } else {
                    folder_probe_interval_ms(preview_active)
                })
                && !session.is_keyboard_hover
                && !session.pointer_pause.freezes_pointer()
                && !pointer_hold
                && should_probe_hover_resolver(
                    preview_active,
                    moved,
                    session.last_user_input_at.map(|at| at.elapsed()),
                )
            {
                session.last_folder_probe = Instant::now();
                session.hover_resolver_hints =
                    get_current_hover_resolver_hints(&mut resolver, &pointer);
                let location = HoverLocation::of(&session.hover_resolver_hints);
                // A look that answered nothing about the place is left alone: it is a
                // question to ask again, not a change to act on. And a fact is only
                // read as a change where both looks answered it, so a folder the shell
                // could not walk out this time is not another place — see
                // `HoverLocation`.
                let differs = location.was_answered()
                    && session
                        .last_cursor_location
                        .as_ref()
                        .map(|previous| hover_location_changed(previous, &location))
                        // The first look at a place is a change like any other: what
                        // is under the pointer is asked about as a view that has just
                        // been opened rather than one that was always there.
                        .unwrap_or(true);

                if differs {
                    // A change that follows recent input is user navigation:
                    // the file under the parked cursor may preview as soon as
                    // the new view has settled, without a mouse move.
                    let user_navigation = recent_elapsed_within(
                        session.last_user_input_at.map(|at| at.elapsed()),
                        HOVER_RESOLVER_INPUT_GRACE_MS,
                    );
                    session.last_cursor_location = Some(location);
                    // The view this location describes is a different one now —
                    // another folder, or the same window searched again — so what
                    // was cached about the last one describes the wrong place: a
                    // folder remembered for the window and the view that answered
                    // for it. A name looked up against those resolves to something
                    // that is not there, or to nothing at all. The answer this tick
                    // already holds was read against the view that has been left, so
                    // it goes with them rather than deciding anything below.
                    clear_shell_view_probe_caches();
                    resolver.forget_window_views();
                    resolver.forget_item();
                    resolver.forget_probe();
                    session.hover_start = None;
                    session.last_focused_key = None;
                    session.last_focused_frame = None;
                    // Reset cursor baseline so we don't mistake stale delta for movement.
                    session.last_cursor_pos = cursor_pos;
                    session.stationary_hover_probe_done = false;

                    // Whether the file the preview on screen is about is still the one
                    // under the pointer, asked of the view that has just answered. A
                    // place re-read in another spelling, a handle taken again, a walk
                    // that failed once and succeeded the next time are all changes to
                    // the *view*, and the file the pointer stands on is a question of its
                    // own, so what the view says now is what answers it. The box the
                    // preview was resolved from is not asked here: it belongs to the
                    // listing that has been left, and a look that answers nothing against
                    // it is not a read that failed — the file is not there any more.
                    // Read the other way, a folder change with nothing under the pointer
                    // left the preview of the old file on screen with nothing to take it
                    // down, which is what an empty folder and a folder pressed into with
                    // Enter both came to look like (see `read_failure_is_the_same_item`
                    // for the hover the box is still the right question for).
                    let still_on_the_file = session.last_file.as_ref().is_some_and(|file| {
                        get_file_under_cursor(&mut resolver, &pointer)
                            .is_some_and(|current| same_path(file, &current))
                    });

                    if !still_on_the_file {
                        // Drain stale GetAsyncKeyState flags from prior navigation,
                        // then remember the press count: only a later navigation key
                        // press may lift this suspension, so key state left over
                        // from the navigation that opened the folder cannot.
                        let _ = navigation_input();
                        keyboard_poll.invalidate();
                        if session.reset_for_folder_change(Instant::now(), user_navigation) {
                            hide_preview();
                        }
                    }
                }
            }

            // Hard gate: after folder change, do not preview until explicit user input.
            if session.suspend_preview_until_user_input {
                // Cooldown: ignore all input for 150ms after folder change to let
                // COM/accessibility settle and to avoid stale keyboard state.
                if let Some(change_time) = session.folder_change_time {
                    if change_time.elapsed() < Duration::from_millis(150) {
                        continue;
                    }
                }

                let navigation_press =
                    session.keyboard_navigation_press_seq != session.keyboard_press_seq_at_suspend;

                // A scroll is deliberate pointer input, so it releases the
                // suspension exactly like a mouse move. The flag is used
                // instead of the raw tick because the cooldown above bails out
                // before this check, which would swallow a one-notch scroll.
                // A folder opened by a click, Enter or a navigation key is user
                // navigation too, so its suspension lifts once the new view has
                // settled and the item under the parked cursor can preview
                // without a mouse move. A navigation key press after the change
                // releases it as well: that press is the user asking for the
                // keyboard preview and must not be swallowed as a baseline.
                if moved
                    || session.scroll_since_move
                    || session.folder_change_user_initiated
                    || navigation_press
                {
                    session.suspend_preview_until_user_input = false;
                    session.allow_keyboard_preview_on_first_observation = navigation_press;
                    // A folder change hands the screen back to the pointer: the item
                    // that landed under a parked cursor previews in the new listing
                    // without a mouse move, the way it always has. A press is the
                    // exception — that is the user asking for the keyboard again —
                    // and takes the screen for the new folder with it. Only the turn
                    // `Prioritize Keyboard` keeps is handed over here; with the setting
                    // off the flag is not what holds the pointer back, and what it says
                    // about the pointer's tolerance is left as the keyboard left it.
                    if prioritize_keyboard {
                        session.keyboard_screen_owner = navigation_press;
                    }
                    session.folder_change_user_initiated = false;
                    session.hover_start = Some(Instant::now());
                    session.stationary_hover_probe_done = false;
                    session.suspended_initial_focus = None;
                    session.folder_change_time = None;
                } else {
                    // Nothing released the gate yet. Keep watching UI Automation
                    // focus changes as a fallback for focus moves that no counted
                    // press explains, such as Explorer restoring focus while the
                    // new view is being built.
                    let mut keyboard_unlocked = false;
                    if should_probe_keyboard_focus(
                        session
                            .last_keyboard_navigation_input_at
                            .map(|at| at.elapsed()),
                    ) && is_foreground_explorer()
                        && session.last_keyboard_focus_probe.elapsed()
                            >= Duration::from_millis(KEYBOARD_FOCUS_PROBE_MS)
                    {
                        session.last_keyboard_focus_probe = Instant::now();
                        if let Some(focused_info) = get_focused_explorer_item(&mut resolver) {
                            let focused_key = FocusedItemKey::new(
                                focused_info.item.name.clone(),
                                &focused_info.item.bounds,
                            );

                            if session.suspended_initial_focus.is_none() {
                                // Record the auto-focused first item
                                // (set by Windows when folder opens)
                                session.suspended_initial_focus = Some(focused_key);
                            } else if session.suspended_initial_focus.as_ref() != Some(&focused_key)
                            {
                                // Focus actually changed — user pressed a navigation key
                                keyboard_unlocked = true;
                            }
                        }
                    }

                    if keyboard_unlocked {
                        session.suspend_preview_until_user_input = false;
                        session.allow_keyboard_preview_on_first_observation = true;
                        // No press released the gate, so this is the new view
                        // settling — the focus moving as the listing is built —
                        // rather than the keyboard taking the screen: where the turn
                        // is what holds the pointer back, the folder change stays the
                        // pointer's, and the keyboard's turn comes back with the
                        // user's own next press.
                        if prioritize_keyboard {
                            session.keyboard_screen_owner = false;
                        }
                        session.folder_change_user_initiated = false;
                        session.suspended_initial_focus = None;
                        session.folder_change_time = None;
                    } else {
                        continue;
                    }
                }
            }

            // A move is "the mouse driving Explorer": resolve the item under the
            // cursor, and drop the preview when that is no longer the file it
            // shows. Another file always takes over, even while the pointer is
            // inside a scrollable preview's region — the region is only about the
            // pointer being on its way to the preview or on it, and the block
            // below tells those two apart by whether anything is under the pointer
            // at all.
            if moved {
                session.last_cursor_pos = cursor_pos;
                session.stationary_search_miss_started_at = None;
                session.stationary_hover_probe_done = false;
                // A real move hands control back to the mouse and ends the scroll the
                // cursor was sitting on.
                session.pointer_pause.clear();
                session.scroll_since_move = false;
                session.keyboard_screen_owner = false;

                // Mouse movement always takes priority - dismiss keyboard hover.
                // The keyboard preview may have been covering the cursor, so the
                // file it showed is latched the way any dismissed hover is: held
                // off the mouse path for the same-file rehover delay, so the
                // handover cannot flash it straight back, and previewable again
                // after that — a pointer left sitting on the file is a user asking
                // for it.
                if session.is_keyboard_hover {
                    if let Some(file) = session.keyboard_file.clone() {
                        session.suppressed.suppress(file);
                    }
                    hide_preview();
                    session.clear_keyboard_hover();
                    session.hover_item_box = None;
                }
                // A mouse move leaves the keyboard focus baseline unknown, so the
                // next focus observed while the user is driving with the keyboard
                // acts immediately. Recording it as a fresh baseline instead would
                // swallow the first key press and keep the mouse preview on screen.
                session.last_focused_key = None;
                session.last_focused_frame = None;
                session.allow_keyboard_preview_on_first_observation = true;

                if let Some(suppressed_file) = session.suppressed.file.clone() {
                    let probed = get_file_under_cursor(&mut resolver, &pointer);
                    let over_explorer = is_cursor_over_explorer_full(pointer.window);
                    session.update_custom_preview_block(
                        probed.as_deref(),
                        (cursor_pos.x, cursor_pos.y),
                        move_threshold,
                        raw_hover.custom || raw_hover.custom_active,
                        over_explorer,
                    );
                    if let Some(current_file) = probed {
                        if same_path(&suppressed_file, &current_file) {
                            session.hover_start = Some(Instant::now());
                            continue;
                        }
                        session.suppressed.clear();
                        session.stationary_search_miss_started_at = None;
                    }
                } else if session.custom_preview_blocked_file.is_some()
                    && session.last_file.is_none()
                {
                    let probed = get_file_under_cursor(&mut resolver, &pointer);
                    let over_explorer = is_cursor_over_explorer_full(pointer.window);
                    session.update_custom_preview_block(
                        probed.as_deref(),
                        (cursor_pos.x, cursor_pos.y),
                        move_threshold,
                        raw_hover.custom || raw_hover.custom_active,
                        over_explorer,
                    );
                }

                // While moving (including list scrolling), avoid heavy accessibility
                // resolution and wait until hover is stable before probing media.
                if session.last_file.is_some() {
                    let active_is_custom = !session.is_keyboard_hover()
                        && session
                            .last_file
                            .as_deref()
                            .is_some_and(|path| cached_config.is_custom_preview(path));

                    if active_is_custom {
                        let mut keep_custom = false;
                        let probed = get_file_under_cursor(&mut resolver, &pointer);
                        let over_explorer = is_cursor_over_explorer_full(pointer.window);
                        session.update_custom_preview_block(
                            probed.as_deref(),
                            (cursor_pos.x, cursor_pos.y),
                            move_threshold,
                            raw_hover.custom || raw_hover.custom_active,
                            over_explorer,
                        );
                        let inside_item = session
                            .hover_item_box
                            .is_some_and(|b| point_in_box(cursor_pos, b));

                        let settling_in_item = raw_hover.custom_settling && inside_item;

                        if let Some(current_file) = probed {
                            if session
                                .last_file
                                .as_ref()
                                .is_some_and(|last| same_path(last, &current_file))
                            {
                                if over_explorer || settling_in_item {
                                    session.custom_missing_file_streak = 0;
                                    session.hover_start = Some(Instant::now());
                                    continue;
                                }
                                dismiss_custom_preview(
                                    &mut session,
                                    (cursor_pos.x, cursor_pos.y),
                                    true,
                                    true,
                                );
                            } else {
                                dismiss_custom_preview(
                                    &mut session,
                                    (cursor_pos.x, cursor_pos.y),
                                    false,
                                    false,
                                );
                            }
                        } else if !inside_item || (!over_explorer && !settling_in_item) {
                            dismiss_custom_preview(
                                &mut session,
                                (cursor_pos.x, cursor_pos.y),
                                !over_explorer,
                                true,
                            );
                        } else if !over_explorer && settling_in_item {
                            keep_custom = true;
                        } else {
                            session.custom_missing_file_streak =
                                session.custom_missing_file_streak.saturating_add(1);
                            if session.custom_missing_file_streak >= 2 {
                                dismiss_custom_preview(
                                    &mut session,
                                    (cursor_pos.x, cursor_pos.y),
                                    true,
                                    true,
                                );
                            } else {
                                keep_custom = true;
                            }
                        }

                        if !keep_custom {
                            session.hover_start = Some(Instant::now());
                        }
                    } else {
                        let mut keep_while_pointer_held = false;
                        if let Some(current_file) = get_file_under_cursor(&mut resolver, &pointer) {
                            if session
                                .last_file
                                .as_ref()
                                .map(|last| same_path(last, &current_file))
                                .unwrap_or(false)
                            {
                                session.hover_start = Some(Instant::now());
                                continue;
                            }
                            // Another file is under the pointer, so this is a hover like
                            // any other and the preview gives way to it — even while the
                            // pointer is inside a scrollable preview's region, which is
                            // why the check below is the "no file at all" case only.
                            session.suppressed.clear();
                            session.stationary_search_miss_started_at = None;
                        } else if pointer_hold {
                            // Nothing under the pointer: it is on its way to (or on) the
                            // preview, or on the spinner standing in for one, which is
                            // not the user leaving the file it shows.
                            keep_while_pointer_held = true;
                        } else if read_failure_is_the_same_item(
                            session.hover_item_box,
                            pointer_item_box(),
                            cursor_pos,
                        ) {
                            // A read that came back with nothing, from the item the preview on
                            // screen is about: what failed is the asking — a walk out through the
                            // shell on a volume slow to answer, a view busy drawing the item it
                            // was just asked for — so the preview is kept with the question asked
                            // again, rather than taken down for a look that failed and put back a
                            // moment later, which is a blink. A read that came back with nothing
                            // from *another* item is a look at an item with no preview of its own,
                            // which is a pointer that has left the file this preview is about: the
                            // preview goes (see `read_failure_is_the_same_item`).
                            keep_while_pointer_held = true;
                        } else if let Some(file) = session.last_file.clone() {
                            session.suppressed.suppress(file);
                        }

                        if !keep_while_pointer_held {
                            hide_preview();
                            session.clear_mouse_hover();
                        }
                    }
                }
                // The clock the hover below is measured against is restarted by the move,
                // so what the file under the pointer has to outlast starts here. A
                // settling delay is the setting that asks for a pointer which has stopped,
                // and this is where a moving one waits it out: with it on, the hover below
                // is not reached at all. With it off — 0, which is where the app starts —
                // a move falls through instead, so the new file under the cursor has a
                // preview put up for it even while the hand is still on its way to it.
                session.hover_start = Some(Instant::now());

                if settling_delay_ms > 0 {
                    continue;
                }
            }

            // Mouse is stationary - check for keyboard navigation
            // Only when Explorer is the foreground window (keyboard input goes there).
            // A move that fell through to here is still a move: it has just handed the
            // screen to the mouse and dropped the focus baseline, and the item the
            // keyboard is on is not read again until the pointer has stopped.
            if !moved
                && should_probe_keyboard_focus(
                    session
                        .last_keyboard_navigation_input_at
                        .map(|at| at.elapsed()),
                )
                && is_foreground_explorer()
                && session.last_keyboard_focus_probe.elapsed()
                    >= Duration::from_millis(KEYBOARD_FOCUS_PROBE_MS)
            {
                session.last_keyboard_focus_probe = Instant::now();
                if let Some(focused_info) = get_focused_explorer_item(&mut resolver) {
                    // The name alone cannot tell two observations apart: a search
                    // can hold the same name in more than one folder, and the box is
                    // what says which of them the keyboard is on. The frame is taken
                    // beside them and is what says the *listing* is another one (see
                    // `the_focus_baseline_is_new`).
                    let focused_key = FocusedItemKey::new(
                        focused_info.item.name.clone(),
                        &focused_info.item.bounds,
                    );
                    let focused_frame = frame_of_focused_item(&focused_info);

                    // **A listing the keyboard has just come into has no baseline yet**: the item it
                    // opens with — a dialog's first row, the folder the user was just in — is the one a
                    // key pressed there moves away from, and comparing it against an item of another
                    // window's is comparing two listings. Read as no change, the first `↓` pressed in a
                    // dialog put nothing up at all (see `the_focus_baseline_is_new`).
                    if session.last_focused_key.is_some()
                        && the_focus_baseline_is_new(session.last_focused_frame, focused_frame)
                    {
                        session.last_focused_key = None;
                        session.allow_keyboard_preview_on_first_observation = true;
                        session.suspended_initial_focus = None;
                    }
                    session.last_focused_frame = focused_frame;

                    if session.last_focused_key.is_none() {
                        if session.allow_keyboard_preview_on_first_observation {
                            // The focus baseline is unknown — the mouse just moved, or
                            // the user unlocked a folder change with the keyboard — so
                            // this first observed item acts immediately instead of
                            // being recorded and waiting for a second key press.
                            session.last_focused_key = Some(focused_key);
                            session.allow_keyboard_preview_on_first_observation = false;

                            // Resolve to a media file and show keyboard preview
                            if let Some(path) =
                                resolve_focused_item_to_path(&mut resolver, &focused_info)
                            {
                                // Dismiss any active mouse hover: the keyboard's own preview
                                // is what is about to replace it.
                                if session.last_file.is_some() && !session.is_keyboard_hover {
                                    hide_preview();
                                    session.dismiss_mouse_hover_for_keyboard();
                                }

                                if session.keyboard_file.as_ref() != Some(&path) {
                                    // Hide previous preview before showing new one
                                    if session.is_keyboard_hover {
                                        hide_preview();
                                    }
                                    session.keyboard_file = Some(path.clone());
                                    session.is_keyboard_hover = true;
                                    session.keyboard_screen_owner = true;
                                    session.clear_custom_preview_guard();
                                    session.suppress_preview_until_cursor_leaves_preview = false;
                                    session.pointer_pause.watch_for_box();
                                    session.video_hover_guard_until = if is_video_file(&path) {
                                        Some(
                                            Instant::now()
                                                + Duration::from_millis(
                                                    VIDEO_HOVER_DISMISS_GRACE_MS,
                                                ),
                                        )
                                    } else {
                                        None
                                    };
                                    show_preview_keyboard(
                                        &path,
                                        focused_info.item.bounds.left,
                                        focused_info.item.bounds.top,
                                        focused_info.item.bounds.right,
                                        focused_info.item.bounds.bottom,
                                        focused_info.item.keyboard_avoid_box(),
                                        focused_info.item.draws_columns(),
                                    );
                                }
                            } else {
                                // Not a media file - hide any keyboard preview
                                if session.is_keyboard_hover {
                                    hide_preview();
                                }
                                // The pointer's own hover is left where it is: a key pressed
                                // onto an item with nothing to show must not take the preview
                                // of the file under the pointer down and put it straight back
                                // up. It goes only where `Prioritize Keyboard` is what holds
                                // the pointer back — there the keyboard owns the screen and
                                // the pointer waits for its turn (see the guard below).
                                if prioritize_keyboard && session.last_file.is_some() {
                                    hide_preview();
                                    session.dismiss_mouse_hover_for_keyboard();
                                }
                                session.clear_keyboard_hover();
                            }
                            continue;
                        }

                        // Nothing to compare against yet and no keyboard input has
                        // claimed this focus, so record it as the baseline only.
                        session.last_focused_key = Some(focused_key);
                    } else if session.last_focused_key.as_ref() != Some(&focused_key) {
                        // Focused item changed - keyboard navigation detected
                        session.last_focused_key = Some(focused_key);
                        session.allow_keyboard_preview_on_first_observation = false;

                        // Resolve to a media file and show keyboard preview
                        if let Some(path) =
                            resolve_focused_item_to_path(&mut resolver, &focused_info)
                        {
                            // Dismiss any active mouse hover: the keyboard's own preview
                            // is what is about to replace it.
                            if session.last_file.is_some() && !session.is_keyboard_hover {
                                hide_preview();
                                session.dismiss_mouse_hover_for_keyboard();
                            }

                            if session.keyboard_file.as_ref() != Some(&path) {
                                // Hide previous preview before showing new one
                                if session.is_keyboard_hover {
                                    hide_preview();
                                }
                                session.keyboard_file = Some(path.clone());
                                session.is_keyboard_hover = true;
                                session.keyboard_screen_owner = true;
                                session.clear_custom_preview_guard();
                                session.suppress_preview_until_cursor_leaves_preview = false;
                                session.pointer_pause.watch_for_box();
                                session.video_hover_guard_until = if is_video_file(&path) {
                                    Some(
                                        Instant::now()
                                            + Duration::from_millis(VIDEO_HOVER_DISMISS_GRACE_MS),
                                    )
                                } else {
                                    None
                                };
                                show_preview_keyboard(
                                    &path,
                                    focused_info.item.bounds.left,
                                    focused_info.item.bounds.top,
                                    focused_info.item.bounds.right,
                                    focused_info.item.bounds.bottom,
                                    focused_info.item.keyboard_avoid_box(),
                                    focused_info.item.draws_columns(),
                                );
                            }
                        } else {
                            // Not a media file - hide any keyboard preview
                            if session.is_keyboard_hover {
                                hide_preview();
                            }
                            // The pointer's own hover is left where it is, for the reason
                            // the first observation leaves it: a key pressed onto an item
                            // with nothing to show must not take the preview of the file
                            // under the pointer down and put it straight back up. It goes
                            // only where `Prioritize Keyboard` holds the pointer back.
                            if prioritize_keyboard && session.last_file.is_some() {
                                hide_preview();
                                session.dismiss_mouse_hover_for_keyboard();
                            }
                            session.clear_keyboard_hover();
                        }
                        continue;
                    }
                }
            }

            // Stationary cursor re-verification ONLY for active custom previews: closes immediately
            // if cursor exited the item/Explorer or another file shifted under a stationary cursor.
            if !moved
                && !session.is_keyboard_hover()
                && session
                    .last_file
                    .as_deref()
                    .is_some_and(|path| cached_config.is_custom_preview(path))
            {
                let over_explorer = is_cursor_over_explorer_full(pointer.window);
                let inside_item = session
                    .hover_item_box
                    .is_some_and(|b| point_in_box(cursor_pos, b));
                let settling_on_item =
                    raw_hover.custom_settling && (session.hover_item_box.is_none() || inside_item);
                if (session.hover_item_box.is_some() && !inside_item)
                    || (!over_explorer && !settling_on_item)
                {
                    dismiss_custom_preview(
                        &mut session,
                        (cursor_pos.x, cursor_pos.y),
                        !over_explorer,
                        true,
                    );
                    session.stationary_hover_probe_done = false;
                    session.hover_start = Some(Instant::now());
                    continue;
                }

                let guard_due = (over_explorer || !settling_on_item)
                    && session.last_custom_guard_check.is_none_or(|t| {
                        t.elapsed() >= Duration::from_millis(CUSTOM_GUARD_RECHECK_MS)
                    });
                if guard_due {
                    session.last_custom_guard_check = Some(Instant::now());
                    resolver.forget_item();
                    let probed = get_file_under_cursor(&mut resolver, &pointer);
                    session.update_custom_preview_block(
                        probed.as_deref(),
                        (cursor_pos.x, cursor_pos.y),
                        move_threshold,
                        raw_hover.custom || raw_hover.custom_active,
                        over_explorer,
                    );
                    match probed {
                        Some(ref current_file)
                            if session
                                .last_file
                                .as_ref()
                                .is_some_and(|last| same_path(last, current_file)) =>
                        {
                            session.custom_missing_file_streak = 0;
                            if let Some(fresh_box) = pointer_item_box() {
                                session.hover_item_box = Some(fresh_box);
                            }
                        }
                        Some(_) => {
                            dismiss_custom_preview(
                                &mut session,
                                (cursor_pos.x, cursor_pos.y),
                                false,
                                false,
                            );
                            session.stationary_hover_probe_done = false;
                            session.hover_start = Some(Instant::now());
                            continue;
                        }
                        None => {
                            if !inside_item {
                                dismiss_custom_preview(
                                    &mut session,
                                    (cursor_pos.x, cursor_pos.y),
                                    false,
                                    true,
                                );
                                session.stationary_hover_probe_done = false;
                                session.hover_start = Some(Instant::now());
                                continue;
                            }
                            session.custom_missing_file_streak =
                                session.custom_missing_file_streak.saturating_add(1);
                            if session.custom_missing_file_streak >= 2 {
                                dismiss_custom_preview(
                                    &mut session,
                                    (cursor_pos.x, cursor_pos.y),
                                    true,
                                    true,
                                );
                                session.stationary_hover_probe_done = false;
                                session.hover_start = Some(Instant::now());
                                continue;
                            }
                        }
                    }
                }
            }

            if session.is_keyboard_hover
                || (prioritize_keyboard && session.keyboard_screen_owner)
                || session.pointer_pause.freezes_pointer()
                || pointer_hold
            {
                continue;
            }

            // Check if we've hovered long enough (mouse hover). The settling delay is
            // asked first and it is the pointer's own: it is measured off the same clock,
            // which a move restarts, so it is how long the hand has been still — a
            // pointer that has only just stopped is held back for its length even with no
            // hover delay in front of it, and 0 asks nothing of the pointer at all.
            if let Some(start) = session.hover_start {
                if start.elapsed() >= hover_delay && start.elapsed() >= settling_delay {
                    if !should_probe_stationary_hover(session.stationary_hover_probe_done) {
                        if let Some(miss_started) = session.stationary_search_miss_started_at {
                            if miss_started.elapsed()
                                >= Duration::from_millis(STATIONARY_SEARCH_MISS_HIDE_MS)
                            {
                                session.dismiss_mouse_hover_with_suppress(None);
                                hide_preview();
                            }
                        }
                        continue;
                    }
                    if session.last_hover_probe.elapsed() < Duration::from_millis(tick_ms) {
                        continue;
                    }
                    session.last_hover_probe = Instant::now();

                    // A scroll the cursor has not moved away from is what makes a
                    // probe that finds nothing dismiss rather than wait.
                    let scroll_driven = session.scroll_since_move;

                    // Try to get file under cursor
                    let resolved = get_file_under_cursor(&mut resolver, &pointer);
                    let over_explorer = is_cursor_over_explorer_full(pointer.window);
                    session.update_custom_preview_block(
                        resolved.as_deref(),
                        (cursor_pos.x, cursor_pos.y),
                        move_threshold,
                        raw_hover.custom || raw_hover.custom_active,
                        over_explorer,
                    );
                    // One probe per parked cursor: this one closes the latch, and the
                    // events that make the file under the cursor a new question — a
                    // move, a wheel tick, a folder change — are what reopen it.
                    session.stationary_hover_probe_done = true;

                    if let Some(file_path) = resolved {
                        if !session
                            .last_file
                            .as_ref()
                            .map(|last| same_path(last, &file_path))
                            .unwrap_or(false)
                        {
                            if session.is_custom_preview_blocked(
                                &file_path,
                                cached_config.is_custom_preview(&file_path),
                                (cursor_pos.x, cursor_pos.y),
                                move_threshold,
                            ) {
                                continue;
                            }
                            if session.suppressed.matches(&file_path) {
                                let required_delay = hover_delay_ms.max(same_file_rehover_delay_ms);
                                if !session.suppressed.rehover_allowed(required_delay) {
                                    // The latch is a delay and not a verdict: the
                                    // probe is left open so the file previews as
                                    // soon as the delay has passed, rather than
                                    // leaving a pointer parked on it unanswered.
                                    session.stationary_hover_probe_done = false;
                                    continue;
                                }
                            }
                            session.suppressed.clear();
                            session.stationary_search_miss_started_at = None;
                            session.last_file = Some(file_path.clone());
                            session.custom_missing_file_streak = 0;
                            session.last_custom_guard_check = Some(Instant::now());
                            // The item this preview is about, as the view drew it: what a
                            // later read that comes back with nothing is compared against
                            // (see `read_failure_is_the_same_item`). The look above is the
                            // one that published it.
                            session.hover_item_box = pointer_item_box();
                            session.video_hover_guard_until = if is_video_file(&file_path) {
                                Some(
                                    Instant::now()
                                        + Duration::from_millis(VIDEO_HOVER_DISMISS_GRACE_MS),
                                )
                            } else {
                                None
                            };
                            // One line per hover shown, so a run that shows none says so by
                            // having none rather than by having nothing to read (see `note_pin_click`).
                            note_pin_click!(
                                "hover {}  at {},{}  win {}",
                                trace_name(&file_path),
                                cursor_pos.x,
                                cursor_pos.y,
                                window_class_of(pointer.window),
                            );
                            show_preview(
                                &file_path,
                                cursor_pos.x,
                                cursor_pos.y,
                                avoid_box_under_cursor(&mut resolver, cursor_pos),
                            );
                        }
                    } else {
                        if scroll_driven {
                            // The scroll left something under the pointer that is not
                            // a media file: drop the preview that scrolled away, the
                            // same way the mouse-move path does.
                            session.dismiss_mouse_hover_with_suppress(Some(Instant::now()));
                            hide_preview();
                            continue;
                        }

                        let search_view_active = session.hover_resolver_hints.is_search_view
                            || is_current_search_view_legacy(&mut resolver, &pointer);
                        if search_view_active {
                            let miss_started = session
                                .stationary_search_miss_started_at
                                .get_or_insert_with(Instant::now);
                            if miss_started.elapsed()
                                >= Duration::from_millis(STATIONARY_SEARCH_MISS_HIDE_MS)
                            {
                                session.dismiss_mouse_hover_with_suppress(Some(Instant::now()));
                                hide_preview();
                                continue;
                            }
                        } else {
                            // A parked pointer that resolves no file, and the window it was over
                            // instead: a hover that never appears is named here by what stood where
                            // the file was (see `note_pin_click`).
                            note_pin_click!(
                                "hover: nothing under the pointer at {},{}  win {}  cls {}",
                                cursor_pos.x,
                                cursor_pos.y,
                                pointer.window.0 as isize,
                                window_class_of(pointer.window),
                            );
                            session.stationary_search_miss_started_at = None;
                        }
                    }
                }
            } else {
                // Initialize hover_start if not moving
                session.stationary_search_miss_started_at = None;
                session.stationary_hover_probe_done = false;
                session.hover_start = Some(Instant::now());
            }
        }
    }

    // Release COM objects explicitly before `_com` drops (`CoUninitialize` runs only if init succeeded).
    drop(resolver);
}

/// Dismiss an active custom mouse hover immediately and optionally latch/suppress the hovered path.
fn dismiss_custom_preview(
    session: &mut HookSession,
    cursor_pos: (i32, i32),
    block: bool,
    suppress: bool,
) {
    if let Some(file) = session.last_file.clone() {
        if block {
            session.block_custom_preview(file.clone(), cursor_pos);
        }
        if suppress {
            session.suppressed.suppress(file);
        }
    }
    if !suppress {
        session.suppressed.clear();
        session.stationary_search_miss_started_at = None;
    }
    session.last_orphan_custom_hide = Some(Instant::now());
    hide_preview();
    session.clear_mouse_hover();
}

/// Answer what the preview side has asked of this one since the last time it asked — a setting turned
/// from the pin's own chrome, the preview shortcut's switch, a line for the click trace, the notice that
/// the run's viewer is a window of its own now.
///
/// The answer is here because the thing asked for is this side's: the file behind a setting, the
/// trace file a click's road is written to, and the viewer the run's hovers are drawn in. A preview thread
/// that flipped a setting would be a second writer to a file these rows write, and one that wrote this log
/// would be a window procedure writing a hook's file (see `TrayMessage`). The queue is empty on almost
/// every pass and costs a `try_recv` for it.
///
/// A test that presses a button of the pin's own calls this rather than the loop, because what it drives
/// is the queue the loop drains: the press asks for the flip, and this side of the seam is what flips.
pub(crate) fn answer_what_the_preview_side_asked() {
    for message in crate::app::seam::take_tray_messages() {
        match message {
            crate::app::seam::TrayMessage::TogglePinAlwaysOnTop => {
                crate::shell::tray::toggle_pin_always_on_top()
            }
            crate::app::seam::TrayMessage::TogglePreviewEnabled => {
                crate::shell::tray::toggle_by_the_toggle_key()
            }
            crate::app::seam::TrayMessage::PinClick(line) => {
                probe_trace::note_a_pin_click_line(&line)
            }
            // A viewer's pin became a window of its own: the hovers have nobody drawing them until this run
            // has a viewer again, and the process that began this one begins it (see `app::viewer`).
            crate::app::seam::TrayMessage::ViewerDetached(pid) => {
                crate::app::viewer::another_viewer_is_owed(pid)
            }
        }
    }
}

/// Whether this tick raises no previews at all: the trigger key holding them back, or the tray's `Enable
/// Preview` row off. The two are one question here because what is left to do about them is one thing — no
/// hover, and whether a pin survives it is `a_pin_may_stand`'s answer.
pub(super) fn previews_are_held_back(previews_allowed: bool, preview_enabled: bool) -> bool {
    !previews_allowed || !preview_enabled
}

/// Whether a held-back tick's one-shot hide is taken: a preview that was showing comes down,
/// except while a cold pin press is owed a promotion through the synthetic hover it raised, or
/// a counted pin press has not been drained by the viewer yet — the press is seen but the owed
/// promotion that follows it is not published, so the hide would take down the hover it is
/// about to raise. The reset that asks this has already spent the one-shot either way, so a
/// hide dropped here is gone rather than replayed on a later tick (see
/// `HookSession::reset_for_hold_back`, `COLD_PIN_PROMOTION_OWED` and `PIN_PRESSES`).
pub(super) fn a_hold_back_hide_is_taken(
    a_preview_was_showing: bool,
    a_cold_pin_is_owed: bool,
    a_pin_press_is_undrained: bool,
) -> bool {
    a_preview_was_showing && !a_cold_pin_is_owed && !a_pin_press_is_undrained
}

/// Whether a pin may stand, and whether the file under the pointer is resolved for the press that names
/// it: **the pin gate is the whole of the setting it speaks for** — the mode and the toggle key's
/// pin gate already ANDed together by the caller (see `the_key_takes_the_pin_down`
/// for the trigger key's own half of it, which is asked beside this one).
///
/// Neither the hover gate nor a key the row for pin mode does not reach takes a standing pin down — that
/// window is the user's — and a run that raises no previews is still one with a pin key (see
/// `request_pin_end` and `publish_the_pointer_file`).
pub(super) fn a_pin_may_stand(pin_enabled: bool) -> bool {
    pin_enabled
}

/// Whether a tick whose previews are held back still runs the pin's own tick below it: where a pin
/// may stand and one is up. `Enable Preview` off holds hovers back and nothing else, so a pin in
/// such a run is followed exactly as one is in a run with previews on — `Update Preview`, the
/// menu's outside-press dismissal and the press bits all live in that tick. A pin that may not
/// stand is being ended by the tick above and is followed nowhere, and where no pin is up the
/// held-back tick is the whole tick, as it was (see `previews_are_held_back`).
pub(super) fn a_standing_pin_is_followed(pin_may_stand: bool, pin_is_up: bool) -> bool {
    pin_may_stand && pin_is_up
}

/// What a cold pin press reads its file from, from whether the keyboard or the mouse moved last,
/// whether a supported listing is in front, and whether `Prioritize Keyboard` is on.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum ColdPinChoice {
    /// The focused item first, falling back to the item under the pointer when it names no file.
    KeyboardThenPointer,
    /// The focused item only: `Prioritize Keyboard` refuses the pointer fallback even when nothing
    /// is focused.
    KeyboardOnly,
    /// The item under the pointer.
    Pointer,
}

/// Which item a cold pin press reads (see `ColdPinChoice`).
///
/// **The keyboard owns the screen while it was the last action over a listing in front** — even
/// when the pointer is over empty space or outside the listing — because the file the user is
/// choosing is the one the arrows or type-ahead put the focus on. `Prioritize Keyboard` keeps the
/// keyboard's answer even when it names no file, rather than letting a parked pointer silently
/// choose another row. A mouse-last press, or a foreground that is not a listing, is always the
/// pointer's.
pub(super) fn cold_pin_choice(
    keyboard_last: bool,
    explorer_fg: bool,
    prioritize_keyboard: bool,
) -> ColdPinChoice {
    if keyboard_last && explorer_fg {
        if prioritize_keyboard {
            ColdPinChoice::KeyboardOnly
        } else {
            ColdPinChoice::KeyboardThenPointer
        }
    } else {
        ColdPinChoice::Pointer
    }
}

/// What a counted cold pin press reads its file from, from the press-time snapshot and whether
/// the wheel moved the listing after the press was counted (see `cold_pin_press_plan`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum ColdPinRead {
    /// Resolve the focused item only; never the pointer.
    KeyboardOnly,
    /// Resolve the focused item, falling back to the pointer at the pressed point.
    KeyboardThenPointer,
    /// Resolve the pointer at the pressed point afresh.
    Pointer,
    /// Resolve only a memo answer at the pressed point that predates the post-press scroll, and
    /// nothing where there is none: a fresh read would name the row that scrolled under the hand.
    PreScrollMemoOnly,
}

/// What a counted cold pin press does with the item memo and what its resolution may read (see
/// `resolve_cold_pin_file`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct ColdPinPressPlan {
    /// Whether the item memo is dropped before resolving: a press the wheel did not follow forgets
    /// any memo a scroll before the press may have left stale, while a press the wheel moved after
    /// keeps the memo it has because it is the only pre-scroll answer left.
    pub(super) forget_item: bool,
    pub(super) read: ColdPinRead,
}

/// What a counted cold pin press reads, from the press-time snapshot's keyboard/foreground answers,
/// the wheel count when the press was counted and the wheel count now, and `Prioritize Keyboard`.
///
/// **A wheel that moved the listing after the press leaves the pressed row behind.** On the pointer
/// path only a memo answer that predates the scroll can name the row that was under the pressed
/// point, and a keyboard-last press still reads the focused item but never falls back to the scrolled
/// pointer (see `ColdPinRead`). A press no wheel followed forgets any memo a scroll before the press
/// may have left and resolves the pressed point afresh.
pub(super) fn cold_pin_press_plan(
    keyboard_last: bool,
    explorer_fg: bool,
    press_wheel_tick: u64,
    wheel_ticks_now: u64,
    prioritize_keyboard: bool,
) -> ColdPinPressPlan {
    let wheel_after_press = wheel_ticks_now != press_wheel_tick;
    let read = if wheel_after_press {
        if keyboard_last && explorer_fg {
            ColdPinRead::KeyboardOnly
        } else {
            ColdPinRead::PreScrollMemoOnly
        }
    } else {
        match cold_pin_choice(keyboard_last, explorer_fg, prioritize_keyboard) {
            ColdPinChoice::KeyboardOnly => ColdPinRead::KeyboardOnly,
            ColdPinChoice::KeyboardThenPointer => ColdPinRead::KeyboardThenPointer,
            ColdPinChoice::Pointer => ColdPinRead::Pointer,
        }
    };

    ColdPinPressPlan {
        forget_item: !wheel_after_press,
        read,
    }
}

/// The file a cold pin press names, from the plan `cold_pin_press_plan` made: the focused item of
/// the listing in front where the keyboard drove, and the item under the pressed point where the
/// mouse did (or as the fallback without `Prioritize Keyboard`), or only a pre-scroll memo answer
/// at that point where the wheel moved the list after the press.
fn resolve_cold_pin_file(
    resolver: &mut ItemResolver,
    read: ColdPinRead,
    press_point: (i32, i32),
) -> Option<PathBuf> {
    if matches!(
        read,
        ColdPinRead::KeyboardOnly | ColdPinRead::KeyboardThenPointer
    ) {
        if let Some(path) = get_focused_explorer_item(resolver)
            .and_then(|focused| resolve_focused_item_to_path(resolver, &focused))
        {
            return Some(path);
        }
        if read == ColdPinRead::KeyboardOnly {
            return None;
        }
    }

    let pointer = PointerTick::of(POINT {
        x: press_point.0,
        y: press_point.1,
    });
    if !is_cursor_over_explorer_full(pointer.window) {
        return None;
    }
    if read == ColdPinRead::PreScrollMemoOnly {
        let window = item_window_of(pointer.window);
        let drawn_in = window
            .as_ref()
            .map(|window| window.drawn_in)
            .unwrap_or_default();
        return resolver.item_under(pointer.point, drawn_in).flatten();
    }
    get_file_under_cursor(resolver, &pointer)
}

/// Whether a pin's `Update Preview → On Hover` follows the pointer: only while hover previews are
/// themselves enabled. With `Enable Preview` off (`Pin Mode Only`, or `Both Mode` with the hover
/// gate off) there is no hover to follow, and a scroll under a parked pointer must not look like
/// one; manual picks still update through `follow_selection` when `pin_update_enabled` is on.
pub(super) fn pin_update_follows_hover(pin_update_on_hover: bool, preview_enabled: bool) -> bool {
    pin_update_on_hover && preview_enabled
}

/// The sleep a held-back tick takes when no standing pin is followed: the Explorer state's own
/// pace, floored at `LONG_SLEEP_MS`. A held-back run has no hover to raise or pointer item to
/// resolve on a clock — a pin press wakes the wait on the press itself (see `wake_tray`) — so the
/// only thing left on the clock is the trigger key's release, and the state ladder paces it:
/// 500 ms while an Explorer window is reachable, minimized or hidden behind the window in front,
/// and `DEEP_SLEEP_MS` with no Explorer window open at all.
pub(super) fn held_back_sleep_ms(state: ExplorerState, tick_ms: u64) -> u64 {
    explorer_pace(state, tick_ms).0.max(LONG_SLEEP_MS)
}

/// Write down who is in front when the gate decides that no listing can be reached: the window, its
/// process, its class, and the region its own rectangle was read as covering.
///
/// The state alone says only that nothing is reachable, and every answer that makes it readable is a
/// fact about the window in front rather than about the loop: a player of this app's left there, a
/// window of somebody else's, and a rectangle that was read as a cover although its class hides
/// nothing (see `foreground_cover_rect` and `a_foreground_of_this_class_covers_what_is_behind`).
/// Written through the preview's own `RHP_PIN_TRACE` log, because it is the same run being read.
fn note_the_window_that_hides_the_shell() {
    if !probe_trace::pin_trace_asked() {
        return;
    }

    let foreground = unsafe { GetForegroundWindow() };
    let mut pid = 0u32;
    let mut name = [0u16; 64];
    let (pid, class) = unsafe {
        GetWindowThreadProcessId(foreground, Some(&mut pid));
        let len = GetClassNameW(foreground, &mut name).max(0) as usize;
        (pid, String::from_utf16_lossy(&name[..len.min(name.len())]))
    };

    let cover = match foreground_cover_rect(foreground) {
        Some(cover) => format!(
            "cover {}, {}, {}, {}",
            cover.left, cover.top, cover.right, cover.bottom
        ),
        None => "cover none".to_string(),
    };

    probe_trace::note_a_pin_trace_line(&format!(
        "hidden by foreground {foreground:?} pid {pid} class {class} {cover}"
    ));
}
