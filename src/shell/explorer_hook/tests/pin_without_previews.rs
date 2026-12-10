use super::*;

/// **`Enable Preview` off is not `Pin Mode` off.** The two settings are different rows, and what the tick
/// does when no preview may be raised is the housekeeping a hover would have had — with the pin left
/// standing, because that window is the user's, and with the file under the pointer still resolved, because
/// the pin key names it (see `previews_are_held_back` and `publish_the_pointer_file`).
///
/// What ends a pin is `Pin Mode → Enable` off, its own close button, or its media going away — and nothing
/// here may end it for the other row. And what may stand and is up is followed on such a tick too:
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
        "`Pin Mode → Enable` off refuses the press and takes the pin down"
    );
    assert!(
        a_pin_may_stand(true),
        "and a pin enabled is a pin the tick resolves a file for, whatever the row above says"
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
        "and a pin that may not stand is being ended, not followed — `Pin Mode → Enable` off and \
         the trigger key's own row keep that answer whatever `Enable Preview` says"
    );
    assert!(
        !a_standing_pin_is_followed(false, false),
        "and neither may stand nor up is the plain no-previews run the cold pin is taken up in"
    );
}
