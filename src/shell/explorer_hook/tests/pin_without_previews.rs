use super::*;

/// **The hover gate off is not the pin gate off.** The two gates are different settings, and what the tick
/// does when no preview may be raised is the housekeeping a hover would have had — with the pin left
/// standing, because that window is the user's, and with the file under the pointer still resolved, because
/// the pin key names it (see `previews_are_held_back` and `publish_the_pointer_file`).
///
/// What ends a pin is the pin gate closing (a mode away from pins, or the toggle key's pin gate
/// turned off), its own close button, or its media going away — and nothing here may end it for
/// the other gate. And what may stand and is up is followed on such a tick too:
/// the pin's own tick below the held-back branch is where `Update Preview` lives, so a held-back
/// tick that ended at that branch left the pin standing and deaf (see `a_standing_pin_is_followed`).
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
        "the hover gate off refuses the press and takes the pin down"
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

/// **A held-back tick's one-shot hide is dropped while a cold pin press is owed a promotion.**
/// The press's synthetic hover is not torn down before it promotes; the reset that asks this
/// still runs and spends the one-shot, so no hide is replayed later at the pin. Every other
/// held-back tick hides a preview that was showing as before.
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

/// **A counted pin press the viewer has not drained is a press still to be answered.** The hook
/// can read the owed flag as false between the press being counted and the viewer publishing its
/// promotion, so an undrained press drops the held-back one-shot hide exactly as an owed one
/// does: the hover is kept for the synthetic hover the viewer is about to raise.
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

/// **A held-back run sleeps on the Explorer state's ladder, floored at the long sleep.** `Pin Mode
/// Only` and a run with `Enable Preview` off no longer poll the pointer every tick: a press wakes
/// the hook's wait through `note_a_pin_press` (see `wake_tray`), so the wait between presses is the
/// one the window state answers with — 500 ms while an Explorer window is reachable, minimized or
/// hidden behind the window in front, and 1000 ms when no Explorer window is open at all.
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

/// **The keyboard is the last action only when its ticket is newer than the mouse's.** Both zero is
/// a run that has seen neither action, and it is the mouse's screen by default.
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

/// **A cold pin press reads the focused item while the keyboard is driving a listing in front**,
/// even when the pointer is on empty space; `Prioritize Keyboard` refuses the pointer fallback,
/// while a mouse-last press or a foreground that is not a listing reads the pointer.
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

/// **A pin only follows the pointer's hover where hovers themselves are enabled.** With previews
/// switched off (`Pin Mode Only`, or `Both` with `Enable Preview` off) a pin still updates on a
/// click or key through `follow_selection`, but scrolling under a parked pointer never follows.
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

/// **A cold press answers from the snapshot taken when the key was pressed.** A wheel that moved
/// the list after the press must not turn a keyboard-last press into the scrolled pointer row, nor
/// let a pointer-last press resolve a fresh row that scrolled under the hand; a wheel that had
/// already moved the list before the press is forgotten and the pressed point read afresh (see
/// `cold_pin_press_plan`).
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
