//! Explorer hook main loop: one pointer reading and one look at the shell per tick decide
//! hover, press/pin answers, preview dismissal, maintenance sweeps, and sleep cadence.
//!
//! INVARIANT: `run_explorer_hook` stays one function in this file — every branch reads and
//! writes the loop's local state, so lifting arms into helpers is a code change, not a move.
//! XREF: tick state in `src/shell/explorer_hook/hook_session.rs::HookSession` and
//! `src/shell/explorer_hook/hover_location.rs::PointerTick`; place in
//! `src/shell/explorer_hook/hover_location.rs::HoverLocation`; pin watch in
//! `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch`; keyboard focus in
//! `src/shell/explorer_hook/focus_items.rs::FocusedItemKey`.

use super::hook_session::{CachedHookConfig, ComGuard, HookSession};
use super::*;
use crate::engines::pdf_viewer::a_documents_window;

/// Input baseline of the last completed hover tick for idle backoff (`hook_is_idle_for_backoff`).
/// Stores seam input tickets, cursor, pointer-button state and `armed`.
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
    /// Record current seam input tickets and `cursor`; clears `pointer_buttons_down`, sets `armed`.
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

    /// Whether a seam ticket moved since `arm`: keyboard edge, click, mouse action, wheel, pin press
    /// (cursor and pointer buttons are checked by the caller).
    fn inputs_changed(&self) -> bool {
        self.keyboard_edge_seq != crate::shell::key_input::keyboard_edge_seq()
            || self.click_ticket != crate::app::seam::click_ticket()
            || self.mouse_action != crate::app::seam::last_mouse_action()
            || self.wheel_ticks != wheel_input::wheel_tick_count()
            || self.pin_press_seq != crate::app::seam::pin_press_seq()
    }
}

/// Whether an idle `ActiveFocus` hover tick may back off: no pin, no active/pending/suppressed
/// preview, probe done, pointer not paused/frozen, no engine page drag, no preview rect or cursor
/// hover surface (`any`/`custom_active`/`custom_settling`), `hover_start` at least `hover_delay`
/// and `settling_delay` old, and neither `should_probe_keyboard_focus` nor
/// `HOVER_RESOLVER_INPUT_GRACE_MS` since last input.
/// CONTRACT: caller also requires `current_state == ActiveFocus`, `idle_baseline.armed`,
/// `!pointer_buttons_down`, `!inputs_changed()`, and `matches_cursor(GetCursorPos)`.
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

/// Runs the Explorer hook loop until `RUNNING` clears; each tick answers pending presses and
/// pending seam messages, runs maintenance sweeps, then advances hover or pinned-tick state.
pub fn run_explorer_hook() {
    // ORDER: declared before `resolver` so `resolver`'s COM interfaces drop before `ComGuard`
    // (`CoUninitialize`); `src/shell/explorer_hook/hook_session.rs::ComGuard`.
    let _com = ComGuard::init_sta();
    // Out-of-context WinEvent hook on its own thread for the listing's selection/focus changes;
    // dropped with the loop: `Drop` posts `WM_QUIT` and joins
    // (`src/shell/explorer_hook/selection_events.rs::SelectionEventWatch`).
    let _selection_events = SelectionEventWatch::start();

    // Shared item-to-file resolver for mouse (`get_file_under_cursor`), keyboard
    // (`get_focused_explorer_item`) and cold-pin lookups: one UI Automation client with batched
    // property requests, Shell window collection, remembered views, item/probe memos
    // (`src/shell/explorer_hook/resolver.rs::ItemResolver`).
    let mut resolver = ItemResolver::new(automation_client());

    let mut session = HookSession::new(
        Instant::now(),
        wheel_input::wheel_tick_count(),
        read_explorer_state(),
    );
    // Pin-following watch: the file the pin shows (`showing`), pointer/keyboard/selection
    // baselines and pending click; default until a pin is up
    // (`src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch`).
    let mut pin_watch = PinUpdateWatch::default();
    // Keyboard-edge gates for the loop's two keyboard polls: `ActiveFocus` navigation/activation
    // (`KeyboardPollCache`) and pinned-tick focus moves (`FocusMovePollCache`). Each re-polls only
    // on a new `keyboard_edge_seq()` or after `KEYBOARD_POLL_RESYNC_MS` (200 ms); between polls held
    // booleans are reused and presses report false (`src/shell/explorer_hook/input.rs`).
    let mut keyboard_poll = KeyboardPollCache::default();
    let mut focus_move_poll = FocusMovePollCache::default();
    // Transition latches that drain standing focus-move press bits: `pin_update_was_enabled` =
    // `Update Preview` was on for the previous pinned tick (off->on transition drains + invalidates
    // `focus_move_poll`); `was_in_pin_tick` = previous tick was pinned (pin close drains + invalidates
    // caches). The pinned poll skips reads while the setting is off; the `ActiveFocus` poll skips
    // them while a pin is up (`src/shell/explorer_hook/input.rs::drain_focus_move_press_bits`).
    let mut pin_update_was_enabled = false;
    let mut was_in_pin_tick = false;
    // Last `click_ticket()` handled on a pinned tick: the first pinned tick baselines the ticket
    // (discarding earlier clicks); later ticks count a new ticket as `clicked =
    // click_outside_ours()` (`src/app/seam.rs::click_ticket`).
    let mut seen_click_ticket: u64 = 0;
    // Pin's shown file decoded on the seam; `refresh` re-reads only when the pin block or its
    // seqlock write count changes, `invalidate` drops both (`src/app/seam.rs::PinnedPathReader`).
    let mut pinned_path_reader = crate::app::seam::PinnedPathReader::default();
    // Pin foreground baseline: `up` (a pinned tick has been read since the pin came up) and
    // `explorer_foreground` (last pinned reading); `read` reports `changed` only when `up` was
    // already true and the bool flipped; `pin_is_down` clears `up`
    // (`src/shell/explorer_hook/pin_front.rs::PinFront`).
    let mut pin_front = PinFront::default();
    // Last stray-player sweep: with no mouse/keyboard preview and no pin up, while
    // `a_player_may_be_running()` it sends `PreviewMessage::KillStrayPlayer` every
    // `VIDEO_PROCESS_SWEEP_MS` (1000 ms).
    let mut last_video_process_sweep = Instant::now();

    const VIDEO_HOVER_DISMISS_GRACE_MS: u64 = 350;
    const STATIONARY_SEARCH_MISS_HIDE_MS: u64 = 180;
    const VIDEO_PROCESS_SWEEP_MS: u64 = 1000;
    const CUSTOM_GUARD_RECHECK_MS: u64 = 50;
    const ORPHAN_CUSTOM_HIDE_THROTTLE_MS: u64 = 100;
    /// UNIT: ms. Idle `ActiveFocus` backoff wait (`HookIdleBaseline`, `hook_is_idle_for_backoff`).
    const HOOK_IDLE_BACKOFF_MS: u64 = 120;
    // `preview_stall_ms` reads the other process's monotonic `GetTickCount64` tick (`tick_millis`)
    // and is only compared against `PREVIEW_STALL_MS` (3000 ms) and logged; sampling every 250 ms is
    // equivalent and far cheaper (`src/app/seam.rs::preview_stall_ms`).
    const PREVIEW_STALL_CHECK_MS: u64 = 250;

    let mut cached_config = CachedHookConfig::capture_initial();
    let mut last_display_signature: Option<DisplaySignature> = None;
    // Input baseline of the last full hover tick for idle backoff (`HookIdleBaseline`): armed after
    // `GetCursorPos` succeeds, disarmed by probe backoff, held-back previews, a pin up, or any
    // non-`ActiveFocus` state; cursor, seam tickets and pointer-button state must be unchanged.
    let mut idle_baseline = HookIdleBaseline::default();
    // Shell collection baseline: `explorer_restart_count()` last seen and when `rebuild_shell` ran;
    // rebuild on restart, or when `shell_windows.is_none()` and `SHELL_COLLECTION_RETRY_MS` elapsed.
    let mut last_explorer_restarts = explorer_restart_count();
    let mut last_shell_build = Instant::now();
    // Automation rebind clock: last ask time and current wait interval (starts
    // `UIA_REBIND_RETRY_MS`, doubles per ask up to `UIA_REBIND_INTERVAL_MAX_MS`).
    let mut last_automation_rebind = Instant::now();
    let mut automation_rebind_interval_ms = UIA_REBIND_RETRY_MS;
    // Probe-count flush clock and trace path: `hook_trace_path()` is `None` unless `RHP_HOOK_TRACE`
    // asked for `<temp>/rhp-hook-trace.log` (`src/shell/explorer_hook/probe_trace.rs`).
    let mut last_probe_flush = Instant::now();
    let probe_trace_path = hook_trace_path();
    // Whether engines of a stalled preview loop were already ended for the current stall; cleared
    // when `preview_stall_ms() < PREVIEW_STALL_MS` (the loop ticks again).
    let mut stalled_preview_engines_ended = false;
    let mut last_preview_stall_check: Option<Instant> = None;

    while RUNNING.load(Ordering::SeqCst) {
        if let Some(path) = probe_trace_path.as_deref() {
            flush_probe_counts(Instant::now(), &mut last_probe_flush, path);
        }

        answer_what_the_preview_side_asked();

        // A stalled preview loop cannot end its engines: when `preview_stall_ms() >= PREVIEW_STALL_MS`
        // (3000 ms), end them once per stall (`end_engines_of_a_stalled_preview`; skips a showing
        // webview document) until the loop ticks again. Quiet age is sampled every
        // `PREVIEW_STALL_CHECK_MS` (250 ms) and only used for comparison and trace logging.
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
        // Explorer restart invalidates the Shell collection and views: proxies into the dead
        // explorer.exe fail permanently (`ItemResolver::rebuild_shell`). Rebuild when
        // `explorer_restart_count()` changes, or when `shell_windows` is still `None` after
        // `SHELL_COLLECTION_RETRY_MS` (1000 ms) — a missing collection answers like a dead one.
        let explorer_restarts = explorer_restart_count();
        if explorer_restarts != last_explorer_restarts
            || (resolver.shell_windows.is_none()
                && last_shell_build.elapsed() >= Duration::from_millis(SHELL_COLLECTION_RETRY_MS))
        {
            last_explorer_restarts = explorer_restarts;
            last_shell_build = Instant::now();
            resolver.rebuild_shell();
            // Both view-probe caches are keyed by HWND and belonged to the old shell
            // (`clear_shell_view_probe_caches`; `src/shell/explorer_hook/probe_trace.rs`).
            clear_shell_view_probe_caches();

            // Nothing on screen belongs to the shell that exists now: hide, reset for env change
            // with `EXPLORER_RESTART_BACKOFF_MS` (1500 ms) and focus baseline cleared, then
            // re-read Explorer state.
            hide_preview();
            let now = Instant::now();
            session.reset_for_env_change(now, EXPLORER_RESTART_BACKOFF_MS, true);
            note_engine_page_drag(session.engine_page_drag);
            session.current_state = read_explorer_state();
            session.last_state_check = now;
        }

        // Rebind an unbounded/missing UI Automation client (`ItemResolver::rebuild_automation`):
        // a client that failed once is never retried otherwise, and an unbounded client is asked
        // for a bounded replacement later. Interval doubles per ask from `UIA_REBIND_RETRY_MS`
        // (2000 ms) to `UIA_REBIND_INTERVAL_MAX_MS` (60000 ms); a bounded client stops the asks.
        if !resolver.automation_bounded
            && last_automation_rebind.elapsed()
                >= Duration::from_millis(automation_rebind_interval_ms)
        {
            last_automation_rebind = Instant::now();
            resolver.rebuild_automation();
            automation_rebind_interval_ms =
                (automation_rebind_interval_ms * 2).min(UIA_REBIND_INTERVAL_MAX_MS);
        }

        // Per-tick probe memo: forget the previous tick's answer so a parked pointer whose list
        // scrolled is probed again (`ItemResolver::forget_probe`).
        resolver.forget_probe();

        // Stray-player sweep: with no mouse hover, no keyboard hover and no pin up, send
        // `PreviewMessage::KillStrayPlayer` every `VIDEO_PROCESS_SWEEP_MS` (1000 ms) while
        // `a_player_may_be_running()`.
        // GOTCHA: `!the_pin_is_up()` is mandatory — `VIDEO_PID` is one player record per viewer and
        // a pin's player overwrites the hover's, so an ungated sweep killed a pinned sound about a
        // second in; the preview side rechecks `a_stray_player_may_be_killed`
        // (`src/ui/preview_window/event_loop.rs`).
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

        // Layout dirty flag (`take_display_change`) starts true for the first baseline and is set by
        // the tray wndproc on `WM_DISPLAYCHANGE`, `WM_DPICHANGED`, and `SPI_SETWORKAREA`
        // `WM_SETTINGCHANGE` (`src/shell/tray/event_loop.rs`). Only a changed signature resets,
        // waiting out `DISPLAY_CHANGE_BACKOFF_MS` (1500 ms).
        if take_display_change() {
            if let Some(display_signature) = current_display_signature() {
                if display_signature_changed(last_display_signature.as_ref(), &display_signature) {
                    last_display_signature = Some(display_signature);
                    clear_shell_view_probe_caches();
                    resolver.forget_window_views();
                    // The monitor scale/geometry the item boxes were read in is gone: forget the
                    // item memo after clearing views/caches above.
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
        // Mode gates apply to invocation only: `preview_enabled` (`AppConfig::hover_gate_allows` =
        // mode allows hover && `preview_enabled`) gates raising hovers; `pin_enabled`
        // (`pin_gate_allows` = mode allows pin && `pin_enabled`) gates pin take-up; plus
        // `the_key_takes_the_pin_down`. Both come from `HookConfigSnapshot`, one rule with the
        // viewer. `HoverPromotion` passes both gates (promotes a live hover); its refusal of a cold
        // press is the viewer's (`cold_pin_invocation_allowed`,
        // `src/ui/preview_window/pin_lifecycle.rs`) — the hook cannot tell a press over a hover from
        // one over nothing and does not try. Standing-pin following and hover state below are
        // governed by `pin_may_stand`, `previews_held_back`, and `pin_update_follows_hover`.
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

        // Trigger key (`TriggerKeyMode`): `Disable` stops previews while held; `Enable` allows them
        // only while held. Disabled trigger key is not polled and holds nothing back. While a pin is
        // up (standing or collapsed into its bubble), `Disable` mode treats the key as up unless
        // `Affect Pin Mode` is on (default off) — a pin is the user's window, closed by its own
        // button; `Enable` mode is not muted (`trigger_key_muted_by_pin`).
        let trigger_key_muted_by_pin = trigger_key_mode == TriggerKeyMode::Disable
            && crate::app::seam::the_pin_is_up()
            && !trigger_key_affect_pin_mode;
        let trigger_key_down = trigger_key_enabled
            && !trigger_key_muted_by_pin
            // GOTCHA: a document window (PDF viewer / Chromium child) owns its keys; treating the
            // trigger key as up stops `a` in a search box from holding previews or ending the pin
            // (`src/engines/pdf_viewer.rs::a_documents_window`).
            && !a_documents_window(unsafe { GetForegroundWindow() })
            && crate::shell::key_input::trigger_is_held();
        // Resync pin-key latch: a release lost between ticks leaves `PIN_MAIN_DOWN` set and every
        // later press counts as a repeat (`src/shell/key_input.rs::resync_pin_main_down`, using the
        // 200 ms quiet rule `A_LATCH_RESYNCS_AFTER_MS`).
        crate::shell::key_input::resync_pin_main_down();
        // Same latch resync for the preview shortcut: `TOGGLE_MAIN_DOWN`
        // (`src/shell/key_input.rs::resync_toggle_main_down`).
        crate::shell::key_input::resync_toggle_main_down();
        let previews_allowed =
            !trigger_key_enabled || trigger_key_mode.allows_previews(trigger_key_down);

        let previews_held_back = previews_are_held_back(previews_allowed, preview_enabled);
        // `the_key_takes_the_pin_down = preview_enabled && !previews_allowed`: the trigger key's
        // "previews off" reaches a standing pin only while the hover gate is on (`Disable`: key
        // held; `Enable`: key not held). The hover gate being off alone leaves a pin standing.
        let the_key_takes_the_pin_down = preview_enabled && !previews_allowed;
        let pin_may_stand = a_pin_may_stand(pin_enabled) && !the_key_takes_the_pin_down;

        // Counted pin press (`pin_press_seq` > `pin_press_answered_seq`) answered before backoff and
        // held-back branches so every tick branch answers it:
        // - standing pin followed (`a_standing_pin_is_followed`): no pointer work; the press toggles
        //   or closes the pin;
        // - else snapshot (`pin_press_snapshot`) + `cold_pin_press_plan`/`resolve_cold_pin_file`
        //   resolve the pressed/focused file only when `pin_may_stand`; the pointer road requires
        //   `is_cursor_over_explorer_full` (cached `a_listing_is_previewed`) so another program or
        //   empty desktop costs no UI Automation walk; publish `None` where no pin may stand.
        // Always `note_pin_press_answered(press_seq)` + `wake_preview_loop()`: the preview loop
        // requeues a press the hook has not answered rather than spending it on an empty pointer
        // file (`src/app/seam.rs::requeue_presses`, `src/ui/preview_window/event_loop.rs`).
        let press_seq = crate::app::seam::pin_press_seq();
        if press_seq != crate::app::seam::pin_press_answered_seq() {
            let pin_is_up = crate::app::seam::the_pin_is_up();
            if !a_standing_pin_is_followed(pin_may_stand, pin_is_up) {
                // Snapshot names the press-time row (`pin_press_snapshot`: keyboard_last,
                // explorer_fg, point, wheel_tick; live reads are the fallback when `has_snapshot`
                // is false). `cold_pin_press_plan`: a wheel after the press (`wheel_ticks_seen() !=
                // press_wheel_tick`) keeps the memo (`forget_item = false`) and reads `KeyboardOnly`
                // when `keyboard_last && explorer_fg`, else `PreScrollMemoOnly`; no post-press wheel
                // forgets the memo and reads the pressed point afresh via `cold_pin_choice`.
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
                // CONTRACT: during backoff only a cursor move beyond
                // `pointer_pause.move_threshold_px(false, dpi)` is handled — re-baseline
                // `last_cursor_pos`, and if `last_file.is_some()` call `hide_preview`,
                // `clear_mouse_hover`, `hover_start = None`; no item probe. Publishes
                // `pin_listing_item_focused(false)` and sleeps `MEDIUM_SLEEP_MS` (150 ms).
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
            // Backoff ended: restart hover timing and mark a fresh probe (`hover_start = now`,
            // `stationary_hover_probe_done = false`) and re-read Explorer state.
            session.hover_start = Some(Instant::now());
            session.stationary_hover_probe_done = false;
            session.current_state = read_explorer_state();
            session.last_state_check = Instant::now();
        }

        if previews_held_back {
            idle_baseline.disarm();
            // `reset_for_hold_back` always runs (spending its one-shot); the hide is skipped via
            // `a_hold_back_hide_is_taken` only while `a_cold_pin_promotion_is_owed()` or
            // `a_pin_press_is_undrained()` (hide would take down the hover a cold press is about to
            // raise) and is then not replayed later.
            let a_preview_was_showing = session.reset_for_hold_back();
            if a_hold_back_hide_is_taken(
                a_preview_was_showing,
                a_cold_pin_promotion_is_owed(),
                a_pin_press_is_undrained(),
            ) {
                hide_preview();
            }
            note_engine_page_drag(session.engine_page_drag);
            // A pin stays on `Enable Preview` off: only `!pin_may_stand` ends it here
            // (`request_pin_end` -> `ask_the_pin_to_come_down`), i.e. the pin gate (`pin_gate_allows`)
            // closed or `the_key_takes_the_pin_down`. Pin gate closed = `Pin Mode` change or toggle
            // key flipping the pin gate (`toggle_by_the_toggle_key`).
            let pin_is_up = crate::app::seam::the_pin_is_up();
            if !pin_may_stand && pin_is_up {
                request_pin_end();
            }
            // Re-read Explorer state on the state-recheck cadence (`explorer_pace(state, tick_ms)`)
            // so `held_back_sleep_ms` below paces by the current state; logs the
            // `HiddenByForeground` transition via `note_the_window_that_hides_the_shell`.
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
            // A followed standing pin (`a_standing_pin_is_followed = pin_may_stand && pin_is_up`)
            // falls through to the pin tick below instead of early-continuing: that tick is the only
            // place `Update Preview` follows a pick, settles an outside press's menu dismissal
            // (`request_pin_menu_dismiss`), and spends mouse press bits (`pinned_mouse_buttons`).
            // Ending the tick here left a pin caused by a cold take-up under `Enable Preview` off
            // standing but deaf.
            if !a_standing_pin_is_followed(pin_may_stand, pin_is_up) {
                // Pin went down while previews are held back: this early `continue` skips the
                // `was_in_pin_tick` reset below, so reset `pin_watch` to default here too or the
                // next pin inherits `arrived`/focus/selection baselines (`PinUpdateWatch::note_shown`
                // preserves them on a swap).
                if was_in_pin_tick {
                    was_in_pin_tick = false;
                    pin_update_was_enabled = false;
                    pin_watch = PinUpdateWatch::default();
                    drain_focus_move_press_bits();
                    focus_move_poll.invalidate();
                    keyboard_poll.invalidate();
                    pinned_path_reader.invalidate();
                }
                // Drain a pin-closed flag here (`take_pin_resumed`, `take_pin_handed_off`) instead
                // of leaving it latched: `reset_for_hold_back` already resets the hover machinery, so
                // `reset_for_pin_resume` has nothing to clear, and a stale flag would apply
                // handed-off suspension when previews turn back on.
                if take_pin_resumed() {
                    let _ = take_pin_handed_off();
                }
                // Held-back tick does not poll the pointer: the press responder above resolves the
                // pressed file, and `held_back_sleep_ms` floors the sleep at `LONG_SLEEP_MS` (500
                // ms). Presses (`note_a_pin_press_at` -> `wake_tray`), trigger edges, and config
                // commits wake `wait_for_the_tray`, so an idle run costs one state look per sleep.
                crate::app::seam::publish_pin_listing_item_focused(false);
                crate::app::seam::wait_for_the_tray(held_back_sleep_ms(
                    session.current_state,
                    tick_ms,
                ));
                continue;
            }
            // Followed pin falls through to the pin tick below (which sleeps `tick_ms` at its end).
        }

        // Pin just closed: reset hover state so nothing left behind (last file, `suppressed` latch,
        // folder-change gate) applies to whatever the pointer is on now
        // (`reset_for_pin_resume`). `handed_off` (pin detached to another program) also re-baselines
        // `last_cursor_pos` and suspends previews until user input (`PIN_HANDED_OFF`).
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

        // Pin-tick gate (`the_pin_is_up` from `PIN_UP`): a pin tick runs at `tick_ms` (never deep
        // sleep) and leaves the hover machinery quiet; only `Update Preview` follows inside it
        // (`PinUpdateWatch`). A pin that is not up clears `pin_front.pin_is_down()` and publishes
        // `pin_listing_item_focused(false)` so the next pin's first reading is its baseline
        // (`src/shell/explorer_hook/pin_front.rs::PinFront`).
        let pin_up = crate::app::seam::the_pin_is_up();
        if !pin_up {
            pin_front.pin_is_down();
            crate::app::seam::publish_pin_listing_item_focused(false);
        }

        if pin_up {
            idle_baseline.disarm();
            // Keep `consumed_wheel_ticks` level with `wheel_tick_count()` while pinned so wheel
            // notches behind the pin are not replayed as a `wheel_scroll` on the first hover tick.
            session.consumed_wheel_ticks = wheel_input::wheel_tick_count();
            session.clear_engine_page_drag();
            note_engine_page_drag(session.engine_page_drag);

            // Pointer sample opened once here (`read_pointer`) for the non-click pinned tick; when
            // the mouse-hook click ticket reports a click, `pointer` is replaced below with
            // `PointerTick::of(click_point())` so the press window and row are judged at the click
            // event's own point (`src/shell/explorer_hook/window_state.rs::pin_menu_dismiss_ask`,
            // `src/app/seam.rs::click_point`).
            let pointer = read_pointer();

            // Keep `session.current_state` fresh on the state-recheck cadence (`explorer_pace`) so
            // the hover ladder does not resume from a stale state when the pin closes or the tick
            // falls through; `current_state` is this loop's pacing input only — the engines' away
            // clock is `src/app/afk.rs` (`src/shell/explorer_hook/window_state.rs::read_explorer_state`).
            let (_, state_recheck_ms) = explorer_pace(session.current_state, tick_ms);
            if session.last_state_check.elapsed() > Duration::from_millis(state_recheck_ms) {
                session.current_state = read_explorer_state();
                session.last_state_check = Instant::now();
            }

            // On a pinned tick the item/view caches are frozen; a foreground flip (`front.changed`)
            // drops them (`resolver.forget_item()`, `forget_window_views()`) because that is when the
            // user is about to pick — a transition, not a timer. A click is not covered here: its
            // shell update lags a tick, which is why `PinUpdateWatch::follow` holds a pending click.
            // GOTCHA: no foreground transition happens on a press inside the already-active frame
            // (only child focus moves); lowering the pin is asked from the press by the mouse hook
            // (`src/shell/explorer_hook/window_state.rs::a_press_puts_us_behind`).
            let explorer_fg = is_foreground_explorer();
            let front = pin_front.read(explorer_fg);
            if front.changed {
                resolver.forget_item();
                resolver.forget_window_views();
            }

            let update = config.pin_update_enabled;
            let on_hover = pin_update_follows_hover(config.pin_update_on_hover, preview_enabled);
            // `pinned_mouse_buttons()` reads the three buttons every pinned tick whatever `Update
            // Preview` says: it spends their press bits and publishes left down/pressed for the pin's
            // own press handling (`src/shell/explorer_hook/input.rs::pinned_mouse_buttons`).
            // `clicked` comes from the mouse-hook event ticket, not polled bits: clicks before the pin
            // opened are never this pin's, and a click's own point survives a fast scroll.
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
                // First pinned tick: baseline `seen_click_ticket` and discard `mouse.picked` (the
                // polled pick bit `pinned_mouse_buttons` drained), which may predate the pin.
                let _ = mouse.picked;
                seen_click_ticket = crate::app::seam::click_ticket();
                false
            };
            // A click tick resolves at `click_point()` (the mouse-hook event's own point), not at
            // the current cursor: a fast scroll or hand move after the click cannot swap the row
            // (`src/app/seam.rs::click_point`).
            let click_pointer = clicked.then(|| {
                let (x, y) = crate::app::seam::click_point();
                PointerTick::of(POINT { x, y })
            });
            let pointer = click_pointer.as_ref().or(pointer.as_ref()).copied();
            let mut focus_move = FocusMoveInput {
                clicked,
                ..Default::default()
            };

            // A press the pin window cannot see (`WS_EX_NOACTIVATE`, no capture: another app, the
            // tray, or the pin's own bubble) is answered here: `pin_menu_dismiss_ask` returns true
            // for a click outside this app's pin/bubble/menu windows; the preview loop then puts the
            // card menu away (`request_pin_menu_dismiss`, `src/ui/preview_window/requests.rs`).
            // XREF: `src/shell/explorer_hook/window_state.rs::pin_menu_dismiss_ask`.
            let published = pin_menu_dismiss_ask(focus_move.clicked, pointer.as_ref());
            if published {
                request_pin_menu_dismiss();
            }

            // `DISMISS` trace line (`note_pin_click!`): press, class of the pointer window (the click
            // point's `PointerTick` when clicked), and whether `pin_menu_dismiss_ask` published.
            // A press read but not published is what probe counters cannot explain.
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

            // `LOOP` trace line (`note_pin_click!`): pinned-tick context before `update` is applied —
            // a press that never reaches here was spent before the hook read it.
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
                    // `Update Preview` was off last pinned tick so focus-move/navigation press bits
                    // were not read: drain them and invalidate the cache before polling resumes, or
                    // a key pressed while static reports as a fresh press now.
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
                // UNIT: ms. `PinUpdateWatch::follow` delay = `max(hover_delay_ms, settling_delay_ms)`
                // so both the hover delay and settling delay must elapse.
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
                // `PIN_LISTING_ITEM_FOCUSED` for `Pin Mode → Shortcuts → In-Focus Only`: whether the
                // pin follows a focused item of the listing's file view (`focused_listing_item &&
                // !press_on_no_item`). Published every pinned tick (false when `Update Preview` is
                // off), false when no pin is up or previews are held back.
                crate::app::seam::publish_pin_listing_item_focused(
                    pin_watch.listing_item_focused(),
                );
            } else {
                // `Update Preview` off: reset `pin_watch` and invalidate `focus_move_poll` so turning
                // it back on starts from the pin's current file rather than old `arrived`/baselines;
                // keyboard/modifier/xbutton reads are skipped, mouse buttons above still read and
                // published. `PIN_LISTING_ITEM_FOCUSED` false.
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
            // Pin just closed, back on hover side: drain standing focus-move/navigation press bits
            // (`drain_focus_move_press_bits`, covering keys the pinned poll skipped) and invalidate
            // `focus_move_poll`, `keyboard_poll`, `pinned_path_reader`, `pin_watch`, so keys pressed
            // behind the pin are not fresh presses now.
            was_in_pin_tick = false;
            pin_update_was_enabled = false;
            // Reset `pin_watch` so the next pin starts fresh rather than inheriting `arrived` and
            // focus/selection baselines from the previous pin (see `PinUpdateWatch::note_shown`).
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

        // `explorer_pace` -> (sleep_ms, state_recheck_ms); custom previews clamp state recheck to
        // `CUSTOM_GUARD_RECHECK_MS` (50 ms).
        let (sleep_ms, mut state_recheck_ms) = explorer_pace(session.current_state, tick_ms);
        if active_is_custom_for_state {
            state_recheck_ms = state_recheck_ms.min(CUSTOM_GUARD_RECHECK_MS);
        }

        // Re-read state on the recheck clock; log only the transition into `HiddenByForeground`.
        if session.last_state_check.elapsed() > Duration::from_millis(state_recheck_ms) {
            let was = session.current_state;
            session.current_state = read_explorer_state();
            session.last_state_check = Instant::now();
            // One `RHP_PIN_TRACE` line on the transition into `HiddenByForeground` (not on every
            // recheck): foreground window/pid/class and cover box
            // (`note_the_window_that_hides_the_shell`; state recheck cadence from `explorer_pace`).
            if session.current_state == ExplorerState::HiddenByForeground
                && was != session.current_state
            {
                note_the_window_that_hides_the_shell();
            }
        }

        if session.current_state != ExplorerState::ActiveFocus {
            idle_baseline.disarm();
        }

        // State ladder (`ExplorerState`): each arm either hides previews and sleeps or promotes to
        // `ActiveFocus`; the hover tick runs only below `ActiveFocus`.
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
                // `VisibleNotFocused`: stay only if the pointer is over Explorer or on a preview hold
                // region (`preview_pointer_hold`), then promote to `ActiveFocus`; otherwise focus-loss
                // reset and sleep (except `custom_settling_on_item` keeps the tick at `tick_ms`).
                // WHY hold check: a preview sits on top of Explorer, so the window under the pointer
                // does not name Explorer; one `read_pointer` answers both `is_cursor_over_explorer_full`
                // and `preview_pointer_hold` (`PointerTick`).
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
                // over_explorer || holds_pointer: promote to ActiveFocus.
                session.current_state = ExplorerState::ActiveFocus;
            }
            ExplorerState::ActiveFocus => {
                // ActiveFocus: fall through to idle backoff / hover tick below.
            }
        }

        // Idle backoff (`hook_is_idle_for_backoff` + cursor/ticket unchanged): publish
        // `HOOK_IDLE_BACKED_OFF`, sleep `HOOK_IDLE_BACKOFF_MS` (120 ms) instead of `tick_ms`, skip
        // `PointerTick::of` (DPI lookup + window hit test) and the hover tick, and `continue` if no
        // edge arrived. Mouse/keyboard hooks call `wake_the_hook_if_idle_backed_off` (clears flag +
        // `wake_tray`); the re-check below covers an edge that fired before the flag was set.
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
                // Re-check after `set_hook_idle_backed_off(true)`: an edge handled just before this
                // store could not clear a flag that was not set yet (`wake_the_hook_if_idle_backed_off`).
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
            // The hover tick's single pointer sample: `GetCursorPos` -> `PointerTick::of` (monitor DPI
            // + window under the point). Every check below uses this `cursor_pos`/`pointer` rather than
            // re-reading the desktop (`src/shell/explorer_hook/hover_location.rs::PointerTick`).
            let mut cursor_pos = POINT::default();
            if GetCursorPos(&mut cursor_pos).is_err() {
                continue;
            }
            idle_baseline.arm(cursor_pos);
            let pointer = PointerTick::of(cursor_pos);

            // `preview_pointer_hold` (published seam state, no local carry-over):
            // - text preview holding (`TEXT_PREVIEW_HOLDING`): pointer inside the published hold
            //   regions (journey + preview); while that flag is set it is the only rule;
            // - running engine page (`ENGINE_PAGE_RUNS`): pointer inside `preview_screen_rect()` or
            //   `ENGINE_PAGE_DRAG` (orbit/pan may leave the page rect);
            // - waiting preview (`WAITING_PREVIEW_HOLDING`): pointer inside `POINTER_ITEM_BOX` (the
            //   spinner follows the hand, so its own box cannot be the hold; no published item box =
            //   no hold).
            // Holds keep a preview from being dismissed and stop the item under the pointer from being
            // resolved; used by the dismissal, hover resolver, mouse hover delay, and moved check
            // (`src/ui/preview_window/pointer.rs::preview_pointer_hold`). The `VisibleNotFocused`
            // branch calls it directly on its own pointer reading.
            let loop_now = Instant::now();

            // ORDER: `mouse_buttons()` before the page-drag rule below — it needs `mouse_button_input`/
            // `mouse_button_press`, and `GetAsyncKeyState` press bits are spent by the first read
            // (`src/shell/explorer_hook/input.rs::mouse_buttons`). Mouse buttons and keyboard keys are
            // disjoint, so this order vs the keyboard read below is otherwise immaterial.
            let MouseButtons {
                active: mouse_button_input,
                pressed: mouse_button_press,
                ..
            } = mouse_buttons();
            idle_baseline.note_pointer_buttons(mouse_button_input);

            // `engine_page_drag`: armed only by a press inside the engine's rectangle while the engine
            // draws a running page (`the_engine_page_runs()` && cursor in `preview_screen_rect()`);
            // stands until a tick finds no mouse button down (`!mouse_button_input`) — the only
            // reading that says the hand let go; a listing-begun drag never arms it. Published via
            // `note_engine_page_drag` before `pointer_hold` is read so `preview_pointer_hold` holds
            // the page through orbit/pan outside its box.
            if mouse_button_press {
                // Arm only when the preview side says a page runs and its published rect covers the
                // pointer (`ENGINE_PAGE_RUNS`, `PREVIEW_SCREEN_RECT`;
                // `src/ui/preview_window/pointer.rs::preview_pointer_hold`).
                session.engine_page_drag = crate::app::seam::the_engine_page_runs()
                    && crate::app::seam::preview_screen_rect()
                        .is_some_and(|rect| point_in_box(cursor_pos, rect));
            } else if !mouse_button_input {
                session.engine_page_drag = false;
            }
            note_engine_page_drag(session.engine_page_drag);

            // Read from published seam facts only; the moment the pointer leaves every hold region
            // the preview is treated as unheld. Passed to `should_dismiss_for_preview_hover` and
            // `pointer_moved_off_the_hovered_item` (`preview_pointer_hold`).
            let pointer_hold = preview_pointer_hold(cursor_pos.x, cursor_pos.y);

            let move_threshold = session.pointer_pause.move_threshold_px(
                session.is_keyboard_hover || session.keyboard_screen_owner,
                pointer.dpi,
            );
            // `moved` = cursor delta > `move_threshold` (scaled by `pointer.dpi`, wider while the
            // keyboard owns the screen) OR `pointer_moved_off_the_hovered_item(last_file.is_some(),
            // pointer_hold, pointer_item_holds(x, y))` = `preview_active && !hold && !on_item`.
            // No published `POINTER_ITEM_BOX` answers `pointer_item_holds` true (no constraint), so a
            // row crossed under the threshold still ends the preview of the file it left
            // (`src/shell/explorer_hook/probe_trace.rs::pointer_moved_off_the_hovered_item`,
            // `src/ui/preview_window/pointer.rs::pointer_item_holds`).
            let moved = (cursor_pos.x - session.last_cursor_pos.x).abs() > move_threshold
                || (cursor_pos.y - session.last_cursor_pos.y).abs() > move_threshold
                || pointer_moved_off_the_hovered_item(
                    session.last_file.is_some(),
                    pointer_hold,
                    pointer_item_holds(cursor_pos.x, cursor_pos.y),
                );
            // ORDER: read navigation keys (and type-ahead/shortcut keys) in one `navigation_input`
            // pass before anything else — `GetAsyncKeyState`'s "pressed since last call" bit is spent
            // by the first read of a key in a tick, and a fresh press is what separates a folder
            // change from a held key (`src/shell/explorer_hook/input.rs::navigation_input`).
            //
            // The keyboard reads are edge-gated (`KeyboardPollCache`): a fresh poll runs only on a
            // new `keyboard_edge_seq()` or after `KEYBOARD_POLL_RESYNC_MS` (200 ms); between polls the
            // cached held booleans are reused and pressed is false. Mouse navigation buttons are
            // polled every tick (`is_mouse_navigation_button_detected`) because the low-level mouse
            // hook lives in the viewer process in two-process mode.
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

            // CONTRACT: `wheel_scroll` only while the wheel drives Explorer — the pointer is over it, or a keyboard
            // preview owns the pointer (`keyboard_owns_pointer`) and the pointer is over a preview surface
            // (`cursor_preview_hover().any()`). `consumed_wheel_ticks` always advances so a tick over anything else
            // cannot be replayed.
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
                // A wheel turn moves the list under a parked cursor, so the file under the pointer is a new question:
                // reopen the probe latch (`stationary_hover_probe_done = false`), restart `hover_start`, and drop the
                // item memo (`resolver.forget_item`) — the pointer has not moved, what it is on has.
                session.stationary_hover_probe_done = false;
                resolver.forget_item();
                session.hover_start = Some(loop_now);

                if keyboard_owns_pointer {
                    // Keyboard preview is up while the wheel turns: the mouse takes over — hide it, clear keyboard hover,
                    // `hover_item_box`, `pointer_pause`, `keyboard_screen_owner`, the focus baseline, and end the
                    // keyboard-focus window (`last_keyboard_navigation_input_at = None`). The keyboard's file is not latched
                    // into `suppressed`, so the mouse may preview it again where the cursor lands.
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
                    // `Prioritize Keyboard` turn with no keyboard preview to close: the wheel hands the screen back to the
                    // pointer (`keyboard_screen_owner = false`) and ends the keyboard-focus window
                    // (`last_keyboard_navigation_input_at = None`), or `should_probe_keyboard_focus` could raise a keyboard
                    // preview over the item the wheel just scrolled under the pointer.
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
                // CONTRACT: a fresh navigation press sets `allow_keyboard_preview_on_first_observation`, so the item it
                // selects acts immediately instead of being recorded and swallowed as a baseline — even when no baseline
                // is stored (folder change, mouse move, startup).
                session.allow_keyboard_preview_on_first_observation = true;
                session.last_focused_frame = None;
                // The press also takes the screen for the keyboard (`keyboard_screen_owner = true`): with
                // `Prioritize Keyboard` on, the parked pointer previews nothing until a move or wheel clears it.
                session.keyboard_screen_owner = true;
            }
            if mouse_button_press || activation_key_press || keyboard_navigation_press {
                session.last_navigation_trigger_at = Some(loop_now);
                // A press acts on the list and can move what is under a parked pointer (a column-header click sorts):
                // `last_navigation_trigger_at` keeps the folder probe at `FOLDER_PROBE_MS` for
                // `FOLDER_PROBE_TRIGGER_MS`, and the item memo is dropped (`resolver.forget_item`).
                resolver.forget_item();
            }

            // Enter activates the focused item and the view is about to change, as with Backspace: hide the hover
            // now (`reset_for_activation_key` latches the shown file in `suppressed`) instead of waiting for the
            // folder probe, which used to leave a preview over an empty folder with nothing to take it down. The
            // folder-change gate below still arms itself, so an Enter-opened folder previews the item under a parked
            // cursor without a move: `folder_change_user_initiated` marks the press as navigation, not a reason to
            // hold the pointer off the listing it opened.
            if activation_key_press {
                if session.reset_for_activation_key() {
                    hide_preview();
                }
                resolver.forget_item();
            }

            // A click on the keyboard preview (`is_keyboard_hover || keyboard_file.is_some()`, not `pointer_hold`,
            // not over any preview surface): a breadcrumb click in the address bar can change the folder without
            // moving the pointer, and the folder probe is skipped while `is_keyboard_hover` — so the press ends the
            // keyboard's turn itself (hide, `clear_keyboard_hover`, `hover_item_box = None`, `pointer_pause.clear`).
            // A press on the preview is not this: a text frame is clicked to read/select it, not to leave it.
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

            // Keyboard previews are placed next to the focused item and can cover the parked cursor. While
            // `KeyboardPointerPause` is watching (`watch_for_box`), `evaluate_box` decides from the preview's own
            // `preview_screen_rect()` whether the pointer is under it; `freezes_pointer()` then holds off every
            // pointer-driven trigger until a real mouse move (with the keyboard move tolerance).
            if session.pointer_pause.is_watching() {
                session
                    .pointer_pause
                    .evaluate_box(cursor_pos, preview_screen_rect());
            }

            // Dismiss a preview when the pointer touches it (`should_dismiss_for_preview_hover`), unless held:
            // - image/engine surface: `pointer_hold` (`src/ui/preview_window/pointer.rs::preview_pointer_hold`) —
            //   text preview regions, a waiting spinner's item box, or an engine page that runs and its drag;
            // - video/player window: `video_hover_guard_until` post-show dismiss grace (`VIDEO_HOVER_DISMISS_GRACE_MS`);
            // - custom preview: always dismissed (`over_custom_preview`).
            // Also hide while `suppress_preview_until_cursor_leaves_preview` and the pointer is still over any
            // preview surface; `reset_for_preview_hover_dismiss` re-arms that flag so a delayed spinner or load
            // result cannot resurrect a stuck preview, and the flag clears once the pointer leaves all surfaces.
            // Keyboard previews own the screen (`pointer_frozen` -> `raw_hover = NONE`): they may cover the parked
            // cursor and are never dismissed by it.
            // Surfaces are the `PreviewCursorHover` bits decoded by `src/app/seam.rs::cursor_preview_hover`
            // (published each tick by `src/ui/preview_window/event_loop.rs::publish_current_preview_hover` from
            // `src/ui/preview_window/hover_facts.rs::cursor_preview_hover`): image = this app's layered preview, pin
            // window or film host (`is_preview_window`); video = player window; engine = engine window/child;
            // custom = spawned custom `.exe` window.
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

            // `guard_active` is the video dismiss grace (`video_hover_guard_until`); `pointer_hold` keeps a preview
            // the pointer works with (see `preview_pointer_hold`) from being dismissed, while a custom preview is
            // dismissed and latched (`block_custom_preview` / `custom_preview_dismissed_pos`).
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

            // Orphan custom-preview safety net: `raw_hover.custom_active && !raw_hover.custom` (a custom `.exe` is
            // live but the pointer is not on it), no hovered file and no pin, throttled to
            // `ORPHAN_CUSTOM_HIDE_THROTTLE_MS` -> `hide_preview()` so no custom `.exe` outlives its hover.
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

            // Folder/location probe (`get_current_hover_resolver_hints`): cadence is `folder_probe_interval_ms`
            // (`FOLDER_PROBE_MS` 200 ms while `has_active_preview()`, else `IDLE_FOLDER_PROBE_MS` 750 ms), forced
            // to `FOLDER_PROBE_MS` while `navigation_trigger_active` (within `FOLDER_PROBE_TRIGGER_MS` of a
            // press). Skipped while `is_keyboard_hover`, `pointer_pause.freezes_pointer()`, `pointer_hold`, or
            // `should_probe_hover_resolver` is false (no preview, not moved, no input within
            // `HOVER_RESOLVER_INPUT_GRACE_MS`). While the keyboard drives, the cursor-based probe stays off: it
            // would resolve the window under the pointer, which is the keyboard preview itself.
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
                // CONTRACT: `differs` requires `HoverLocation::was_answered` (at least one of folder, search root,
                // URL, view hwnd read); a look that answered nothing is skipped and `last_cursor_location` is left
                // alone, not treated as a change. `hover_location_changed` compares a fact only when both looks
                // answered it (see `HoverLocation` / `location_fact_key`).
                let differs = location.was_answered()
                    && session
                        .last_cursor_location
                        .as_ref()
                        .map(|previous| hover_location_changed(previous, &location))
                        // No previous location: the first answered look counts as a change, so the view is treated as
                        // just-opened rather than as always-there.
                        .unwrap_or(true);

                if differs {
                    // `user_navigation`: input within `HOVER_RESOLVER_INPUT_GRACE_MS`, so the new folder-change gate lifts
                    // itself once the view settles instead of waiting for a mouse move.
                    let user_navigation = recent_elapsed_within(
                        session.last_user_input_at.map(|at| at.elapsed()),
                        HOVER_RESOLVER_INPUT_GRACE_MS,
                    );
                    session.last_cursor_location = Some(location);
                    // The view changed (another folder, a tab/search re-read, a new view hwnd): drop every answer cached
                    // against the old view — `clear_shell_view_probe_caches` (window->real-folder and Explorer-class
                    // caches), `resolver.forget_window_views()` (views, dialog/pane/other-manager folders),
                    // `resolver.forget_item()` (item memo), `resolver.forget_probe()` (per-tick probe memo) — plus the
                    // focus baseline and hover clock; `last_cursor_pos` is re-baselined so the next move check is not a
                    // stale delta.
                    clear_shell_view_probe_caches();
                    resolver.forget_window_views();
                    resolver.forget_item();
                    resolver.forget_probe();
                    session.hover_start = None;
                    session.last_focused_key = None;
                    session.last_focused_frame = None;
                    // UNIT: re-baseline `last_cursor_pos` at the new place so the next move check is measured from here.
                    session.last_cursor_pos = cursor_pos;
                    session.stationary_hover_probe_done = false;

                    // `still_on_the_file`: ask the view that just answered (`get_file_under_cursor`) whether it still
                    // resolves `session.last_file` (`same_path`). Do not use the old `hover_item_box` here: it belongs to
                    // the listing that has been left, so a `None` against it is not a failed read
                    // (`read_failure_is_the_same_item` is the moved-pointer rule for that box). Reading it the other way
                    // left the old preview up on a folder change with nothing under the pointer — an empty folder, or a
                    // folder pressed into with Enter — with nothing to take it down.
                    let still_on_the_file = session.last_file.as_ref().is_some_and(|file| {
                        get_file_under_cursor(&mut resolver, &pointer)
                            .is_some_and(|current| same_path(file, &current))
                    });

                    if !still_on_the_file {
                        // Drain stale `GetAsyncKeyState` press bits from the navigation (`navigation_input`) and invalidate
                        // `keyboard_poll`; `reset_for_folder_change` records
                        // `keyboard_press_seq_at_suspend = keyboard_navigation_press_seq`, so only a later navigation press
                        // lifts the gate (`navigation_press` below).
                        let _ = navigation_input();
                        keyboard_poll.invalidate();
                        if session.reset_for_folder_change(Instant::now(), user_navigation) {
                            hide_preview();
                        }
                    }
                }
            }

            // Folder-change gate: `suspend_preview_until_user_input` blocks every preview until released below
            // (`moved`, `scroll_since_move`, `folder_change_user_initiated`, or `navigation_press`).
            if session.suspend_preview_until_user_input {
                // UNIT: 150 ms cooldown after `folder_change_time` before any release check: lets
                // COM/accessibility settle and avoids stale keyboard state.
                if let Some(change_time) = session.folder_change_time {
                    if change_time.elapsed() < Duration::from_millis(150) {
                        continue;
                    }
                }

                let navigation_press =
                    session.keyboard_navigation_press_seq != session.keyboard_press_seq_at_suspend;

                // CONTRACT: the gate releases on `moved || scroll_since_move || folder_change_user_initiated ||
                // navigation_press`:
                // - `scroll_since_move` (not the raw wheel tick) because the cooldown above `continue`s before this
                //   check, and `consumed_wheel_ticks` has already taken the tick;
                // - `folder_change_user_initiated`: the folder was opened by a click, Enter or navigation key, so the
                //   suspension lifts once the new view has settled and the item under the parked cursor can preview
                //   without a mouse move;
                // - `navigation_press` (`keyboard_navigation_press_seq != keyboard_press_seq_at_suspend`): a later key
                //   press asks for keyboard preview and sets `allow_keyboard_preview_on_first_observation` so it is not
                //   swallowed as a baseline.
                if moved
                    || session.scroll_since_move
                    || session.folder_change_user_initiated
                    || navigation_press
                {
                    session.suspend_preview_until_user_input = false;
                    session.allow_keyboard_preview_on_first_observation = navigation_press;
                    // A folder change hands the screen back to the pointer (`keyboard_screen_owner = navigation_press` only
                    // when `Prioritize Keyboard`): the item now under a parked cursor previews without a move, while a
                    // navigation press keeps the keyboard's turn. With `Prioritize Keyboard` off, `keyboard_screen_owner`
                    // is not what holds the pointer back, so it is left as the keyboard left it (including the
                    // `move_threshold_px` tolerance).
                    if prioritize_keyboard {
                        session.keyboard_screen_owner = navigation_press;
                    }
                    session.folder_change_user_initiated = false;
                    session.hover_start = Some(Instant::now());
                    session.stationary_hover_probe_done = false;
                    session.suspended_initial_focus = None;
                    session.folder_change_time = None;
                } else {
                    // Nothing released the gate yet: fallback focus watch. Runs only when `should_probe_keyboard_focus`
                    // (keyboard navigation input within `KEYBOARD_FOCUS_INPUT_GRACE_MS`), Explorer is foreground, and
                    // `KEYBOARD_FOCUS_PROBE_MS` has elapsed since the last probe — catches focus moves no counted press
                    // explains (e.g. the new view still being built).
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
                                // First observation: record it as `suspended_initial_focus` (Windows' auto-focused first item on
                                // folder open).
                                session.suspended_initial_focus = Some(focused_key);
                            } else if session.suspended_initial_focus.as_ref() != Some(&focused_key)
                            {
                                // Focus differs from the recorded initial focus: unlock without a counted press.
                                keyboard_unlocked = true;
                            }
                        }
                    }

                    if keyboard_unlocked {
                        session.suspend_preview_until_user_input = false;
                        session.allow_keyboard_preview_on_first_observation = true;
                        // No counted press released the gate, so the screen stays the pointer's where `Prioritize Keyboard` is
                        // on (`keyboard_screen_owner = false`); the keyboard's turn returns only with the user's own next
                        // press.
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

            // `moved`: the mouse is driving Explorer. Re-baseline cursor and latches, dismiss a keyboard hover
            // (latching its file in `suppressed`), apply suppression/custom-block bookkeeping, and if a preview is
            // showing drop it unless the pointer is still on the same file (custom previews keep it only while
            // `over_explorer || settling_in_item`); another file always takes over, even inside a scrollable
            // preview's hold region, which is consulted only in the no-file branches below (`pointer_hold`,
            // `read_failure_is_the_same_item`).
            if moved {
                session.last_cursor_pos = cursor_pos;
                session.stationary_search_miss_started_at = None;
                session.stationary_hover_probe_done = false;
                // A real move hands control back to the mouse: clear `pointer_pause`, `scroll_since_move`,
                // `keyboard_screen_owner`.
                session.pointer_pause.clear();
                session.scroll_since_move = false;
                session.keyboard_screen_owner = false;

                // Mouse movement dismisses a keyboard hover: latch its file in `suppressed` (`SuppressedHover`)
                // before hiding, so the handover cannot flash it straight back; it is previewable again after
                // `max(hover_delay_ms, same_file_rehover_delay_ms)` — a pointer left parked on it is the user asking.
                if session.is_keyboard_hover {
                    if let Some(file) = session.keyboard_file.clone() {
                        session.suppressed.suppress(file);
                    }
                    hide_preview();
                    session.clear_keyboard_hover();
                    session.hover_item_box = None;
                }
                // A move makes the keyboard focus baseline unknown (`last_focused_key` / `last_focused_frame = None`,
                // `allow_keyboard_preview_on_first_observation = true`): the next observed focus acts at once instead
                // of being recorded as a new baseline and swallowing the first key press.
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

                // A preview is showing (`last_file`): the moved pointer must decide whether it is still on that file.
                // Custom previews re-probe and `dismiss_custom_preview`; other previews keep it only for the same file,
                // a `pointer_hold`, or `read_failure_is_the_same_item`; otherwise `hide_preview` and `clear_mouse_hover`.
                // With no preview up this block is skipped and the item is not resolved here.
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
                            // Another file is under the pointer: this is a hover like any other and the preview gives way — even
                            // inside a scrollable preview's hold region, which is why `pointer_hold` is checked only in the
                            // no-file branches below.
                            session.suppressed.clear();
                            session.stationary_search_miss_started_at = None;
                        } else if pointer_hold {
                            // Nothing under the pointer and `pointer_hold`: it is on its way to (or on) the preview, or on the
                            // waiting spinner's item box (`src/ui/preview_window/pointer.rs::preview_pointer_hold`) — not leaving
                            // the file.
                            keep_while_pointer_held = true;
                        } else if read_failure_is_the_same_item(
                            session.hover_item_box,
                            pointer_item_box(),
                            cursor_pos,
                        ) {
                            // `read_failure_is_the_same_item` (`src/shell/explorer_hook/probe_trace.rs`): a `None` answer confined
                            // to the item the preview is about (`hover_item_box` == `pointer_item_box()` and the pointer still
                            // inside it) is a failed ask (slow shell walk, busy view), so keep the preview and ask again rather
                            // than blink; a `None` that found another item (another or no published box) means the pointer left
                            // the file and the preview goes.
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
                // The hover clock (`hover_start`) restarts on every move. `settling_delay_ms > 0` waits out a moving
                // pointer: `continue` skips the hover below until the hand has been still for it. With 0 (default,
                // `DEFAULT_SETTLING_DELAY_MS`) a move falls through, so the new file previews even while the hand is
                // still moving.
                session.hover_start = Some(Instant::now());

                if settling_delay_ms > 0 {
                    continue;
                }
            }

            // Stationary-pointer keyboard focus check; skipped on a `moved` tick (a move that fell through is
            // still a move: it handed the screen to the mouse and dropped the focus baseline). Runs only when
            // `should_probe_keyboard_focus` (keyboard navigation input within `KEYBOARD_FOCUS_INPUT_GRACE_MS`),
            // Explorer is foreground, and `KEYBOARD_FOCUS_PROBE_MS` elapsed since the last probe.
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
                    // `FocusedItemKey` = name + item box: a search results list can hold the same name in two folders, and
                    // the box tells those rows apart. `frame_of_focused_item` is taken beside it and tells a different
                    // listing apart (`the_focus_baseline_is_new`).
                    let focused_key = FocusedItemKey::new(
                        focused_info.item.name.clone(),
                        &focused_info.item.bounds,
                    );
                    let focused_frame = frame_of_focused_item(&focused_info);

                    // A new listing has no baseline yet: a dialog's first row can match the folder it opened from. If the
                    // frame differs (`the_focus_baseline_is_new`), clear the baseline and let this observation act
                    // (`allow_keyboard_preview_on_first_observation = true`), or the first arrow pressed in the new listing
                    // would read as no change and preview nothing.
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
                            // `allow_keyboard_preview_on_first_observation`: the baseline is unknown (mouse moved, keyboard press,
                            // wheel, folder-gate unlock, or listing-frame change), so this first observed item acts immediately
                            // instead of being recorded and waiting for a second key press.
                            session.last_focused_key = Some(focused_key);
                            session.allow_keyboard_preview_on_first_observation = false;

                            // Resolve the focused item; `Some(path)` raises the keyboard preview below.
                            if let Some(path) =
                                resolve_focused_item_to_path(&mut resolver, &focused_info)
                            {
                                // Mouse hover is replaced by the keyboard preview (`dismiss_mouse_hover_for_keyboard` clears mouse
                                // hover, `suppressed`, `hover_start`, and the custom guard).
                                if session.last_file.is_some() && !session.is_keyboard_hover {
                                    hide_preview();
                                    session.dismiss_mouse_hover_for_keyboard();
                                }

                                if session.keyboard_file.as_ref() != Some(&path) {
                                    // Hide the previous keyboard preview (if any) before `show_preview_keyboard`.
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
                                // `resolve_focused_item_to_path` returned `None` (no nameable file): hide any keyboard preview.
                                if session.is_keyboard_hover {
                                    hide_preview();
                                }
                                // The pointer's hover stays: a key pressed onto an item with nothing to show must not take the
                                // pointer's preview down and put it straight back up. It goes only where `Prioritize Keyboard` is on
                                // and a mouse hover is showing; `clear_keyboard_hover` clears the keyboard fields.
                                if prioritize_keyboard && session.last_file.is_some() {
                                    hide_preview();
                                    session.dismiss_mouse_hover_for_keyboard();
                                }
                                session.clear_keyboard_hover();
                            }
                            continue;
                        }

                        // No baseline and no keyboard input claimed it: record this focus as the baseline only.
                        session.last_focused_key = Some(focused_key);
                    } else if session.last_focused_key.as_ref() != Some(&focused_key) {
                        // Focused item changed: keyboard navigation — record it and preview it below.
                        session.last_focused_key = Some(focused_key);
                        session.allow_keyboard_preview_on_first_observation = false;

                        // Resolve the focused item; `Some(path)` raises the keyboard preview below.
                        if let Some(path) =
                            resolve_focused_item_to_path(&mut resolver, &focused_info)
                        {
                            // Mouse hover is replaced by the keyboard preview (`dismiss_mouse_hover_for_keyboard` clears mouse
                            // hover, `suppressed`, `hover_start`, and the custom guard).
                            if session.last_file.is_some() && !session.is_keyboard_hover {
                                hide_preview();
                                session.dismiss_mouse_hover_for_keyboard();
                            }

                            if session.keyboard_file.as_ref() != Some(&path) {
                                // Hide the previous keyboard preview (if any) before `show_preview_keyboard`.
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
                            // `resolve_focused_item_to_path` returned `None` (no nameable file): hide any keyboard preview.
                            if session.is_keyboard_hover {
                                hide_preview();
                            }
                            // The pointer's hover stays, as in the first-observation branch: a key on an item with nothing to show
                            // must not take the pointer's preview down and put it back up. It goes only where `Prioritize Keyboard`
                            // holds the pointer back (`keyboard_screen_owner`).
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

            // Stationary-cursor re-verification for an active custom preview (`!moved`, not keyboard, `last_file`
            // is custom): dismiss at once when the pointer leaves `hover_item_box` or Explorer (except
            // `raw_hover.custom_settling` on the item). Then, every `CUSTOM_GUARD_RECHECK_MS` while
            // `over_explorer || !settling_on_item`, re-probe (`get_file_under_cursor`): dismiss when another file
            // is under the pointer, when nothing resolved and the pointer left the item, or after
            // `custom_missing_file_streak >= 2`.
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

            // Hover-duration gate: `hover_start.elapsed() >= hover_delay && >= settling_delay`, both from the same
            // clock. A move restarts `hover_start`, so `settling_delay_ms` is the pointer's own rest time and adds
            // no wait when 0 (`DEFAULT_SETTLING_DELAY_MS`).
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

                    // `scroll_since_move`: a probe that finds nothing after a scroll dismisses rather than waits.
                    let scroll_driven = session.scroll_since_move;

                    let resolved = get_file_under_cursor(&mut resolver, &pointer);
                    let over_explorer = is_cursor_over_explorer_full(pointer.window);
                    session.update_custom_preview_block(
                        resolved.as_deref(),
                        (cursor_pos.x, cursor_pos.y),
                        move_threshold,
                        raw_hover.custom || raw_hover.custom_active,
                        over_explorer,
                    );
                    // One stationary probe per parked cursor (`stationary_hover_probe_done` closes the latch); a move, wheel
                    // tick or folder change reopens it (`stationary_hover_probe_done = false`).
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
                                    // `SuppressedHover` is a delay, not a verdict: reopening the probe latch lets the file preview as soon
                                    // as `max(hover_delay_ms, same_file_rehover_delay_ms)` passes.
                                    session.stationary_hover_probe_done = false;
                                    continue;
                                }
                            }
                            session.suppressed.clear();
                            session.stationary_search_miss_started_at = None;
                            session.last_file = Some(file_path.clone());
                            session.custom_missing_file_streak = 0;
                            session.last_custom_guard_check = Some(Instant::now());
                            // `hover_item_box`: the item box the look above published (`pointer_item_box()`), compared by
                            // `read_failure_is_the_same_item` against a later `None` read.
                            session.hover_item_box = pointer_item_box();
                            session.video_hover_guard_until = if is_video_file(&file_path) {
                                Some(
                                    Instant::now()
                                        + Duration::from_millis(VIDEO_HOVER_DISMISS_GRACE_MS),
                                )
                            } else {
                                None
                            };
                            // `note_pin_click!` trace line per hover raised (gated on `RHP_HOOK_TRACE` or `RHP_PIN_TRACE`): a run
                            // that shows no hover has no hover line in the click trace.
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
                            // `scroll_driven` and nothing resolved: drop the preview that scrolled away, the same way the mouse-move
                            // path does (`dismiss_mouse_hover_with_suppress`).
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
                            // Parked pointer over a non-search view that resolves no file: trace the window it was over
                            // (`note_pin_click!`) and clear the stationary search-miss timer.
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
                // `hover_start` is None (e.g. after a keyboard preview or reset): arm the mouse hover clock and clear
                // the stationary miss/probe latches.
                session.stationary_search_miss_started_at = None;
                session.stationary_hover_probe_done = false;
                session.hover_start = Some(Instant::now());
            }
        }
    }

    // ORDER: drop COM interfaces (`resolver`) before the `ComGuard` (`_com`) runs `CoUninitialize`
    // (`src/shell/explorer_hook/hook_session.rs::ComGuard`).
    drop(resolver);
}

/// Dismiss an active custom mouse hover: latch/suppress the hovered path per flags, then `hide_preview`.
/// CONTRACT: `block` latches `custom_preview_blocked_file` + `custom_preview_dismissed_pos`
/// (`block_custom_preview`); `suppress` latches `suppressed` (`SuppressedHover`); `!suppress` clears
/// `suppressed` and `stationary_search_miss_started_at`. Always stamps `last_orphan_custom_hide`, hides
/// the preview, and clears the mouse-hover fields (`clear_mouse_hover`), leaving keyboard hover alone.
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

/// Drain `TrayMessage`s sent by the preview side since the last pass and answer them on this side.
/// Messages (`src/app/seam.rs::TrayMessage`): `TogglePinAlwaysOnTop` ->
/// `crate::shell::tray::toggle_pin_always_on_top`; `TogglePreviewEnabled` ->
/// `crate::shell::tray::toggle_by_the_toggle_key`; `PinClick(line)` ->
/// `probe_trace::note_a_pin_click_line`; `ViewerDetached(pid)` ->
/// `crate::app::viewer::another_viewer_is_owed`.
/// WHY answered here: config writes stay single-writer on the tray side (settings have a file behind
/// them), the click-trace file is owned by the hook process, and the tray process owns viewer spawning
/// (`src/app/viewer.rs`). The queue is empty on nearly every pass: one lock-free ring `pop`
/// (`take_tray_messages`), or `try_recv` in the single-process fallback.
/// XREF: tests pressing the pin's own button call this instead of the loop — the press queues the ask
/// and this side flips it (`src/ui/preview_window/tests/pin_cards.rs`).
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
            // `ViewerDetached`: a viewer's pin detached into its own window; the run's hovers have no drawer until
            // a replacement viewer is spawned (`src/app/viewer.rs::another_viewer_is_owed`).
            crate::app::seam::TrayMessage::ViewerDetached(pid) => {
                crate::app::viewer::another_viewer_is_owed(pid)
            }
        }
    }
}

/// Whether this tick raises no previews at all: `!previews_allowed` (`trigger_key_enabled &&
/// !trigger_key_mode.allows_previews(trigger_key_down)`) or `!preview_enabled` (the hover gate,
/// `AppConfig::hover_gate_allows`: hover mode + `Enable Preview`).
/// CONTRACT: pin survival is decided separately by `pin_may_stand`
/// (`a_pin_may_stand(pin_gate_allows) && !the_key_takes_the_pin_down`), not by this predicate.
pub(super) fn previews_are_held_back(previews_allowed: bool, preview_enabled: bool) -> bool {
    !previews_allowed || !preview_enabled
}

/// Whether a held-back tick's one-shot hide is taken: a preview that was showing comes down, except
/// while a cold pin press is owed a promotion through the synthetic hover it raised
/// (`a_cold_pin_promotion_is_owed` / `COLD_PIN_PROMOTION_OWED`), or a counted pin press has not been
/// drained by the viewer yet (`a_pin_press_is_undrained` / `PIN_PRESSES`) — the hide would take down
/// the hover it is about to raise.
/// CONTRACT: `HookSession::reset_for_hold_back` has already spent the one-shot either way, so a hide
/// dropped here is not replayed on a later tick.
pub(super) fn a_hold_back_hide_is_taken(
    a_preview_was_showing: bool,
    a_cold_pin_is_owed: bool,
    a_pin_press_is_undrained: bool,
) -> bool {
    a_preview_was_showing && !a_cold_pin_is_owed && !a_pin_press_is_undrained
}

/// `pin_may_stand` term: the pin gate allows a pin to stand or be taken up.
/// `pin_enabled` is the caller's `HookConfigSnapshot::pin_gate_allows` (`AppConfig::pin_gate_allows`:
/// `preview_mode.allows_pin() && pin_enabled`).
/// CONTRACT: the caller ANDs `!the_key_takes_the_pin_down` for the trigger key's half (see
/// `the_key_takes_the_pin_down`); the result is `pin_may_stand`, used to gate `resolve_cold_pin_file`
/// for a cold press (see `publish_the_pointer_file`), `a_standing_pin_is_followed`, and
/// `request_pin_end` when it turns false while a pin is up. Neither the hover gate nor a trigger key
/// that does not reach pin mode ends a standing pin — that window is the user's.
pub(super) fn a_pin_may_stand(pin_enabled: bool) -> bool {
    pin_enabled
}

/// Whether a held-back tick still runs the pin's own tick: `pin_may_stand && pin_is_up`.
/// `Enable Preview` off holds hovers back only; a pin that may stand is followed exactly as with
/// previews on — `Update Preview`, the outside-press menu dismissal and the press bits all live in that
/// tick. A pin that may not stand is being ended above and is followed nowhere; with no pin up the
/// held-back tick is the whole tick (see `previews_are_held_back`).
pub(super) fn a_standing_pin_is_followed(pin_may_stand: bool, pin_is_up: bool) -> bool {
    pin_may_stand && pin_is_up
}

/// What a cold pin press reads its file from, from `keyboard_last`, `explorer_fg` (a supported listing in
/// front) and `Prioritize Keyboard`; see `cold_pin_choice`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum ColdPinChoice {
    /// Focused item first; if it names no file, fall back to the item under the pointer.
    KeyboardThenPointer,
    /// Focused item only: `Prioritize Keyboard` refuses the pointer fallback even when nothing is focused.
    KeyboardOnly,
    /// The item under the pointer.
    Pointer,
}

/// Which item a cold pin press reads (see `ColdPinChoice`).
/// CONTRACT: `keyboard_last && explorer_fg` -> `KeyboardOnly` with `Prioritize Keyboard`, else
/// `KeyboardThenPointer`; everything else -> `Pointer`. The keyboard owns the screen while it was the
/// last action over a listing in front (`explorer_fg` = `is_foreground_explorer`), even with the pointer
/// over empty space or outside the listing: the file being chosen is what arrows/type-ahead focused.
/// `Prioritize Keyboard` keeps the keyboard's answer even when it names no file rather than letting a
/// parked pointer pick another row. A mouse-last press or a non-listing foreground is the pointer's.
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

/// What a counted cold pin press reads, from the press-time snapshot and whether the wheel moved the
/// listing after the press was counted; see `cold_pin_press_plan`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum ColdPinRead {
    /// Focused item only; never the pointer.
    KeyboardOnly,
    /// Focused item, falling back to the pointer at the pressed point.
    KeyboardThenPointer,
    /// The pointer at the pressed point, read afresh.
    Pointer,
    /// Only a memo answer (`resolver.item_under`) at the pressed point that predates the post-press scroll,
    /// and nothing where there is none: a fresh read would name the row that scrolled under the hand.
    PreScrollMemoOnly,
}

/// What a counted cold pin press does with the item memo (`forget_item`) and what its resolution may read
/// (`read`); see `resolve_cold_pin_file`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct ColdPinPressPlan {
    /// Whether the item memo is dropped before resolving (`forget_item = !wheel_after_press`): a press no
    /// post-press wheel followed forgets any memo a pre-press scroll may have left stale; a press the wheel
    /// moved after keeps the memo because it is the only pre-scroll answer left.
    pub(super) forget_item: bool,
    pub(super) read: ColdPinRead,
}

/// What a counted cold pin press reads, from the press-time snapshot's `keyboard_last`/`explorer_fg`,
/// the wheel count at the press and now, and `Prioritize Keyboard` (see `ColdPinPressPlan`).
/// CONTRACT:
/// - wheel after the press (`wheel_ticks_now != press_wheel_tick`): `KeyboardOnly` when
///   `keyboard_last && explorer_fg`, else `PreScrollMemoOnly`; `forget_item = false`;
/// - no wheel after the press: `cold_pin_choice` mapped to `ColdPinRead`; `forget_item = true`.
///
/// GOTCHA: `prioritize_keyboard` is not consulted after a post-press wheel moves the listing: a
/// keyboard-last press reads only the focused item and never falls back to the scrolled pointer.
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

/// The file a cold pin press names, from the plan `cold_pin_press_plan` made.
/// CONTRACT: `KeyboardOnly`/`KeyboardThenPointer` resolve the focused item first
/// (`get_focused_explorer_item` -> `resolve_focused_item_to_path`); `KeyboardOnly` returns `None`
/// rather than fall back. Otherwise the pointer is resolved at `press_point` only when over Explorer:
/// `PreScrollMemoOnly` reads `resolver.item_under` (memo only, no fresh read); the rest call
/// `get_file_under_cursor`.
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

/// Whether a pin's `Update Preview → On Hover` follows the pointer: `pin_update_on_hover &&
/// preview_enabled`. With the hover gate off (`Pin Mode Only`, or `Both Mode` with `Enable Preview`
/// off) there is no hover to follow, and a scroll under a parked pointer must not look like one;
/// manual picks still update through `PinUpdateWatch::follow_selection`
/// (`src/shell/explorer_hook/pin_watch.rs`) when `pin_update_enabled` is on.
pub(super) fn pin_update_follows_hover(pin_update_on_hover: bool, preview_enabled: bool) -> bool {
    pin_update_on_hover && preview_enabled
}

/// The sleep a held-back tick takes when no standing pin is followed: `explorer_pace(state, tick_ms).0`
/// floored at `LONG_SLEEP_MS` (500 ms).
/// CONTRACT: `NoExplorerWindows` -> `DEEP_SLEEP_MS` (1000 ms); `AllMinimized`/`HiddenByForeground` ->
/// `LONG_SLEEP_MS`; `VisibleNotFocused` -> 500 (150 floored); `ActiveFocus` -> `max(tick_ms, 500)`
/// (`tick_ms` may exceed the floor, up to the `sanitize_tick_ms` clamp 1000).
/// WHY: a held-back run does not poll the pointer every tick; pin presses (`note_a_pin_press_at`) and
/// the trigger edge (`src/shell/key_input.rs::note_trigger_edge`) wake `wait_for_the_tray` through
/// `wake_tray`, so the state ladder paces the idle wait.
pub(super) fn held_back_sleep_ms(state: ExplorerState, tick_ms: u64) -> u64 {
    explorer_pace(state, tick_ms).0.max(LONG_SLEEP_MS)
}

/// Write down who is in front when the state gate decides no listing is reachable: foreground window
/// handle, pid, class, and `foreground_cover_rect`'s cover box (or `cover none`).
/// WHY: `HiddenByForeground` says only that nothing is reachable; the readable answer is a fact about
/// the foreground window — a player of this app's left there, somebody else's window, or a rectangle
/// read as cover although its class hides nothing (`a_foreground_of_this_class_covers_what_is_behind`).
/// CONTRACT: no output unless `probe_trace::pin_trace_asked` (`RHP_PIN_TRACE`); writes through
/// `probe_trace::note_a_pin_trace_line` to the shared `rhp-pin-trace.log` the preview side also writes
/// (`src/ui/preview_window/pin_trace.rs`).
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
