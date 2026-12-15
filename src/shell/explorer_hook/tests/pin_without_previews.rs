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
