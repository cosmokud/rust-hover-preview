use super::*;

/// Held-back tick gates: the hover gate and the pin gate are independent settings.
/// CONTRACT:
/// - `previews_are_held_back(previews_allowed, preview_enabled) = !previews_allowed || !preview_enabled`; `previews_allowed = !trigger_key_enabled || trigger_key_mode.allows_previews(trigger_key_down)`, `preview_enabled = AppConfig::hover_gate_allows` (`src/config/config/app_config.rs::AppConfig::hover_gate_allows`).
/// - `a_pin_may_stand(pin_enabled) = pin_enabled`; the caller passes `HookConfigSnapshot::pin_gate_allows` (`src/shell/explorer_hook/hook_session.rs::HookConfigSnapshot`; `preview_mode.allows_pin() && pin_enabled`) and ANDs `!the_key_takes_the_pin_down` (`preview_enabled && !previews_allowed`).
/// - `a_standing_pin_is_followed(pin_may_stand, pin_is_up) = pin_may_stand && pin_is_up`.
///
/// INVARIANT: a held-back tick ends a standing pin only when `!pin_may_stand && pin_is_up` (`request_pin_end`); hover gate off alone leaves it standing — that window is the user's. A counted cold pin press resolves its file from the press-time snapshot only when `pin_may_stand` (`src/shell/explorer_hook/main_loop.rs::resolve_cold_pin_file`) and publishes it through `publish_the_pointer_file`.
/// INVARIANT: a pin that may stand and is up is followed on a held-back tick by falling through to the pin tick, the only place `Update Preview`, `request_pin_menu_dismiss`, and `pinned_mouse_buttons` (`src/shell/explorer_hook/input.rs::pinned_mouse_buttons`) run; ending at the held-back branch left the pin standing and deaf.
/// XREF: `src/shell/explorer_hook/main_loop.rs::previews_are_held_back`, `a_pin_may_stand`, `a_standing_pin_is_followed`; `src/app/seam.rs::publish_the_pointer_file`.
#[test]
fn a_run_with_no_previews_still_resolves_a_file_and_still_keeps_a_pin() {
    assert!(
        previews_are_held_back(false, true),
        "the trigger key holding hovers back is the same no-hovers the row is"
    );
    assert!(
        previews_are_held_back(true, false),
        "and the `Enable Preview` row off is the other"
    );
    assert!(
        !previews_are_held_back(true, true),
        "with previews allowed the tick is the hover's, exactly as it was"
    );

    assert!(
        !a_pin_may_stand(false),
        "the pin gate closed refuses the press and takes the pin down"
    );
    assert!(
        a_pin_may_stand(true),
        "and a pin gate open is a pin the tick resolves a file for, whatever the mode above says"
    );

    assert!(
        a_standing_pin_is_followed(true, true),
        "a pin that may stand and is up is followed on a held-back tick: `Update Preview` lives in \
         the pin's own tick, and `Enable Preview` off must not end that tick before it runs"
    );
    assert!(
        !a_standing_pin_is_followed(true, false),
        "and where no pin is up there is nothing to follow, so the held-back tick is the whole tick \
         and ends with the pointer file published for the pin key"
    );
    assert!(
        !a_standing_pin_is_followed(false, true),
        "and a pin that may not stand is being ended, not followed — the pin gate closed and \
         the trigger key's own row keep that answer whatever the hover gate says"
    );
    assert!(
        !a_standing_pin_is_followed(false, false),
        "and neither may stand nor up is the plain no-previews run the cold pin is taken up in"
    );
}

/// Held-back one-shot hide: `a_hold_back_hide_is_taken(a_preview_was_showing, a_cold_pin_is_owed, a_pin_press_is_undrained) = a_preview_was_showing && !a_cold_pin_is_owed && !a_pin_press_is_undrained`.
/// WHY: a cold pin press is owed a promotion through the synthetic hover it raised (`COLD_PIN_PROMOTION_OWED`, published by the preview loop's `publish_cold_pin_promotion_owed`); hiding now would take that hover down and bump `HIDDEN_EPOCH` before the pin settles.
/// CONTRACT: `HookSession::reset_for_hold_back` runs on every held-back tick and returns whether a preview was showing, even when the hide is dropped; its one-shot is spent either way, so a dropped hide is not replayed later.
/// XREF: `src/shell/explorer_hook/main_loop.rs::a_hold_back_hide_is_taken`, `src/shell/explorer_hook/hook_session.rs::HookSession::reset_for_hold_back`, `src/app/seam.rs::COLD_PIN_PROMOTION_OWED`.
#[test]
fn a_hold_back_hide_is_dropped_only_for_an_owed_cold_pin() {
    assert!(
        a_hold_back_hide_is_taken(true, false, false),
        "a preview showing on a held-back tick is hidden when no cold pin is owed"
    );
    assert!(
        !a_hold_back_hide_is_taken(true, true, false),
        "the held-back one-shot hide is dropped while a cold pin press is owed its promotion"
    );
    assert!(
        !a_hold_back_hide_is_taken(false, false, false),
        "and with nothing showing there is no hide to send"
    );
    assert!(
        !a_hold_back_hide_is_taken(false, true, false),
        "nor while a cold pin is owed and the hook session had no hover state"
    );
}

/// A counted pin press the viewer has not drained also drops the held-back one-shot hide: `a_pin_press_is_undrained()` is `PIN_PRESSES != 0` (`src/app/seam.rs`), true between `note_a_pin_press_at` counting a press and the preview loop draining it.
/// WHY: the hook can read `COLD_PIN_PROMOTION_OWED` as false before the viewer publishes its promotion, so the undrained press is the signal keeping the hover for the synthetic hover the viewer is about to raise.
/// GOTCHA: the preview loop swaps `PIN_PRESSES` to `0` on drain (`src/app/seam.rs::take_presses`) and requeues it (`src/app/seam.rs::requeue_presses`) until the hook has answered the press.
/// XREF: `src/shell/explorer_hook/main_loop.rs::a_hold_back_hide_is_taken`, `src/app/seam.rs::a_pin_press_is_undrained`, `PIN_PRESSES`.
#[test]
fn a_hold_back_hide_is_dropped_while_a_counted_pin_press_is_undrained() {
    assert!(
        !a_hold_back_hide_is_taken(true, false, true),
        "a preview showing on a held-back tick stays while a counted pin press is undrained"
    );
    assert!(
        !a_hold_back_hide_is_taken(true, true, true),
        "and the same holds when the owed promotion is already published"
    );
    assert!(
        !a_hold_back_hide_is_taken(false, false, true),
        "with nothing showing there is still no hide to send"
    );
    assert!(
        a_hold_back_hide_is_taken(true, false, false),
        "once the press is drained the held-back hide is taken as before"
    );
}

/// Held-back tick sleep when no standing pin is followed: `held_back_sleep_ms(state, tick_ms) = explorer_pace(state, tick_ms).0.max(LONG_SLEEP_MS)`; the pointer is not polled every tick.
/// CONTRACT (UNIT: ms): `NoExplorerWindows` -> `DEEP_SLEEP_MS` 1000; `AllMinimized`/`HiddenByForeground` -> `LONG_SLEEP_MS` 500; `VisibleNotFocused` -> `MEDIUM_SLEEP_MS` 150 floored to 500; `ActiveFocus` -> `tick_ms` (clamped `8..=1000` by `src/config/config/defaults.rs::sanitize_tick_ms`, may exceed 500) floored to 500.
/// GOTCHA: only the held-back early-continue branch (no followed standing pin) sleeps this; a followed standing pin falls through to the pin tick and sleeps `tick_ms`.
/// WHY: pin presses (`src/app/seam.rs::note_a_pin_press_at`), trigger edges (`src/shell/key_input.rs::note_trigger_edge`), and config commits call `wake_tray`, waking `wait_for_the_tray`.
/// XREF: `src/shell/explorer_hook/main_loop.rs::held_back_sleep_ms`, `src/shell/explorer_hook/window_state.rs::explorer_pace`.
#[test]
fn a_held_back_tick_sleeps_at_the_long_sleep_floor_or_the_deep_row() {
    for (state, expected) in [
        (ExplorerState::ActiveFocus, 500),
        (ExplorerState::VisibleNotFocused, 500),
        (ExplorerState::AllMinimized, 500),
        (ExplorerState::HiddenByForeground, 500),
        (ExplorerState::NoExplorerWindows, 1000),
    ] {
        assert_eq!(
            held_back_sleep_ms(state, 15),
            expected,
            "{state:?} sleeps the held-back pace"
        );
    }

    assert_eq!(
        held_back_sleep_ms(ExplorerState::NoExplorerWindows, 600),
        1000,
        "the deep row is the state's own pace, not a floor over the tick"
    );
    assert_eq!(
        held_back_sleep_ms(ExplorerState::ActiveFocus, 600),
        600,
        "and a tick longer than the floor is still the tick"
    );
}

/// `the_last_action_is_the_keyboard(kb, mouse)` (`src/app/seam.rs`): `kb > mouse` over the monotonic action tickets (`last_keyboard_action`, `last_mouse_action`).
/// CONTRACT: ties (`kb == mouse`) and `(0, 0)` (neither action seen) answer `false` — the mouse's screen by default; `keyboard_was_the_last_action` compares the current tickets.
/// XREF: `src/app/seam.rs::the_last_action_is_the_keyboard`, `keyboard_was_the_last_action`.
#[test]
fn the_last_action_is_the_keyboard_compares_the_two_tickets() {
    use crate::app::seam::the_last_action_is_the_keyboard;

    assert!(
        !the_last_action_is_the_keyboard(0, 0),
        "a run that has seen neither action is not the keyboard's"
    );
    assert!(
        the_last_action_is_the_keyboard(1, 0),
        "a keyboard ticket without a mouse ticket after it is the keyboard's"
    );
    assert!(
        !the_last_action_is_the_keyboard(0, 1),
        "and a mouse ticket with no keyboard ticket after it is the mouse's"
    );
    assert!(the_last_action_is_the_keyboard(2, 1));
    assert!(
        !the_last_action_is_the_keyboard(2, 2),
        "a tie is not the keyboard's"
    );
    assert!(!the_last_action_is_the_keyboard(1, 2));
}

/// `cold_pin_choice(keyboard_last, explorer_fg, prioritize_keyboard)`: which item a cold pin press reads.
/// CONTRACT: `keyboard_last && explorer_fg` -> `KeyboardOnly` when `prioritize_keyboard`, else `KeyboardThenPointer`; every other combination -> `Pointer`.
/// `explorer_fg` is `is_foreground_explorer()` (a previewable listing in front via `src/shell/explorer_hook/focus_items.rs::is_explorer_window`); keyboard-last over a listing reads the focused item even with the pointer on empty space. `KeyboardOnly` refuses the pointer fallback when nothing is focused; a mouse-last press or a non-listing foreground reads the pointer.
/// XREF: `src/shell/explorer_hook/main_loop.rs::cold_pin_choice`, `ColdPinChoice`; `src/shell/explorer_hook/window_state.rs::is_foreground_explorer`.
#[test]
fn a_cold_pin_press_reads_the_keyboard_or_the_pointer_by_the_last_action() {
    use ColdPinChoice::*;

    assert_eq!(
        cold_pin_choice(true, true, true),
        KeyboardOnly,
        "keyboard-last over a listing with Prioritize Keyboard reads only the focused item"
    );
    assert_eq!(
        cold_pin_choice(true, true, false),
        KeyboardThenPointer,
        "keyboard-last over a listing without Prioritize Keyboard falls back to the pointer"
    );
    assert_eq!(
        cold_pin_choice(false, true, true),
        Pointer,
        "a mouse-last press is the pointer even with Prioritize Keyboard on"
    );
    assert_eq!(
        cold_pin_choice(false, true, false),
        Pointer,
        "a mouse-last press is the pointer"
    );
    assert_eq!(
        cold_pin_choice(true, false, true),
        Pointer,
        "a keyboard-last press in another program is still no listing's"
    );
    assert_eq!(
        cold_pin_choice(true, false, false),
        Pointer,
        "and Prioritize Keyboard does not make a listing of another program"
    );
    assert_eq!(cold_pin_choice(false, false, false), Pointer);
}

/// `pin_update_follows_hover(pin_update_on_hover, preview_enabled) = pin_update_on_hover && preview_enabled`; `preview_enabled` is the hover gate (`AppConfig::hover_gate_allows`: hover mode allows hover && the `Enable Preview` row, evaluated into `HookConfigSnapshot`).
/// With hovers off (`Pin Mode Only`, or `Both Mode` with `Enable Preview` off) a pin still updates on a click or key through `PinUpdateWatch::follow_selection` while `pin_update_enabled` is on, but a wheel notch under a parked pointer is not a selection witness, so it never follows.
/// XREF: `src/shell/explorer_hook/main_loop.rs::pin_update_follows_hover`, `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::follow_selection`, `src/config/config/app_config.rs::hover_gate_allows`.
#[test]
fn a_pin_only_follows_a_hover_where_hovers_are_enabled() {
    assert!(
        pin_update_follows_hover(true, true),
        "hover-update on with previews enabled is the hover-following pin"
    );
    assert!(
        !pin_update_follows_hover(true, false),
        "hover-update on is no follow where previews are disabled"
    );
    assert!(
        !pin_update_follows_hover(false, true),
        "hover-update off is no follow even with previews enabled"
    );
    assert!(!pin_update_follows_hover(false, false));
}

/// `cold_pin_press_plan(keyboard_last, explorer_fg, press_wheel_tick, wheel_ticks_now, prioritize_keyboard)` answers from the press-time snapshot (`src/app/seam.rs::pin_press_snapshot`: `keyboard_last`, `explorer_fg`, `point`, `wheel_tick`), never from the live row under the hand.
/// CONTRACT:
/// - wheel after the press (`wheel_ticks_now != press_wheel_tick`): `forget_item = false`; `read = KeyboardOnly` when `keyboard_last && explorer_fg`, else `PreScrollMemoOnly` (only the `resolver.item_under` memo at the pressed point, never a fresh row). `prioritize_keyboard` is not consulted after a post-press wheel.
/// - no post-press wheel: `forget_item = true` (drops any item memo a pre-press scroll may have left stale); `read` maps `cold_pin_choice(...)` to `KeyboardOnly` / `KeyboardThenPointer` / `Pointer`.
///
/// XREF: `src/shell/explorer_hook/main_loop.rs::cold_pin_press_plan`, `ColdPinPressPlan`, `ColdPinRead`, `resolve_cold_pin_file`.
#[test]
fn a_cold_press_plan_reads_the_press_time_snapshot() {
    use ColdPinRead::*;

    let plan: ColdPinPressPlan = cold_pin_press_plan(false, true, 10, 10, false);
    assert!(
        plan.forget_item,
        "a press no wheel followed forgets a memo a scroll before the press may have left stale"
    );
    assert_eq!(plan.read, Pointer, "and reads the pressed point afresh");

    let plan = cold_pin_press_plan(true, true, 10, 11, false);
    assert!(
        !plan.forget_item,
        "a wheel that moved after the press keeps the pre-scroll memo"
    );
    assert_eq!(
        plan.read, KeyboardOnly,
        "a keyboard-last press still reads the focused item and never falls back to the scrolled pointer"
    );

    let plan = cold_pin_press_plan(true, true, 10, 11, true);
    assert_eq!(
        plan.read, KeyboardOnly,
        "Prioritize Keyboard reaches the same keyboard-only answer after a post-press scroll"
    );

    let plan = cold_pin_press_plan(false, true, 10, 11, false);
    assert!(!plan.forget_item);
    assert_eq!(
        plan.read, PreScrollMemoOnly,
        "a pointer-last press reads only a memo that predates the post-press scroll, never a fresh row"
    );

    let plan = cold_pin_press_plan(true, true, 10, 10, false);
    assert!(plan.forget_item);
    assert_eq!(
        plan.read, KeyboardThenPointer,
        "with no wheel after the press a keyboard-last press keeps its pointer fallback at the pressed point"
    );
}
