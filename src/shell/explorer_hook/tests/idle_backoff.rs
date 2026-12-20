use super::main_loop::hook_is_idle_for_backoff;
use super::*;
use crate::shell::explorer_hook::hook_session::HookSession;

/// A session that is over Explorer, has just finished a stationary probe with
/// nothing shown, and has been quiet long past the input grace windows.
fn an_idle_session(now: Instant) -> HookSession {
    let mut session = HookSession::new(now, 0, ExplorerState::ActiveFocus);
    session.hover_start = Some(now - Duration::from_secs(10));
    session.stationary_hover_probe_done = true;
    session.last_user_input_at = Some(now - Duration::from_secs(10));
    session.last_keyboard_navigation_input_at = Some(now - Duration::from_secs(10));
    session
}

fn zero() -> Duration {
    Duration::ZERO
}

#[test]
fn an_idle_session_with_nothing_shown_may_back_off() {
    let now = Instant::now();
    let session = an_idle_session(now);

    assert!(
        hook_is_idle_for_backoff(
            &session,
            false,
            zero(),
            zero(),
            PreviewCursorHover::NONE,
            None
        ),
        "nothing shown, nothing pending, no pin: the idle cadence is allowed"
    );
}

#[test]
fn a_pin_an_active_preview_or_any_pending_hover_keeps_the_full_tick() {
    let now = Instant::now();
    let base = an_idle_session(now);

    let check = |session: &HookSession,
                 pin_up: bool,
                 hover_delay: Duration,
                 settling_delay: Duration,
                 hover: PreviewCursorHover,
                 rect: Option<(i32, i32, i32, i32)>| {
        assert!(
            !hook_is_idle_for_backoff(session, pin_up, hover_delay, settling_delay, hover, rect),
            "this state must keep the full tick and its PointerTick::of"
        );
    };

    check(&base, true, zero(), zero(), PreviewCursorHover::NONE, None);

    let mut session = an_idle_session(now);
    session.last_file = Some(PathBuf::from("listing/a note.txt"));
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    let mut session = an_idle_session(now);
    session.keyboard_file = Some(PathBuf::from("listing/a note.txt"));
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    let mut session = an_idle_session(now);
    session.is_keyboard_hover = true;
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    let mut session = an_idle_session(now);
    session.suspend_preview_until_user_input = true;
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    let mut session = an_idle_session(now);
    session.stationary_search_miss_started_at = Some(now);
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    let mut session = an_idle_session(now);
    session.stationary_hover_probe_done = false;
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    let mut session = an_idle_session(now);
    session.pointer_pause.watch_for_box();
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    let mut session = an_idle_session(now);
    session.engine_page_drag = true;
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    let mut session = an_idle_session(now);
    session.suppress_preview_until_cursor_leaves_preview = true;
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    let mut session = an_idle_session(now);
    session.was_custom_preview_active = true;
    check(
        &session,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        None,
    );

    check(
        &base,
        false,
        zero(),
        zero(),
        PreviewCursorHover::NONE,
        Some((0, 0, 10, 10)),
    );

    check(
        &base,
        false,
        zero(),
        zero(),
        PreviewCursorHover {
            image: true,
            ..PreviewCursorHover::NONE
        },
        None,
    );

    check(
        &base,
        false,
        zero(),
        zero(),
        PreviewCursorHover {
            custom_active: true,
            ..PreviewCursorHover::NONE
        },
        None,
    );

    check(
        &base,
        false,
        zero(),
        zero(),
        PreviewCursorHover {
            custom_settling: true,
            ..PreviewCursorHover::NONE
        },
        None,
    );
}

#[test]
fn hover_delays_and_the_recent_input_graces_keep_the_full_tick() {
    let now = Instant::now();

    let mut session = an_idle_session(now);
    session.hover_start = Some(now);
    assert!(
        !hook_is_idle_for_backoff(
            &session,
            false,
            Duration::from_millis(300),
            Duration::from_millis(0),
            PreviewCursorHover::NONE,
            None
        ),
        "the hover dwell has not elapsed yet"
    );
    assert!(
        !hook_is_idle_for_backoff(
            &session,
            false,
            Duration::from_millis(0),
            Duration::from_millis(300),
            PreviewCursorHover::NONE,
            None
        ),
        "the settling delay has not elapsed yet"
    );

    let mut session = an_idle_session(now);
    session.last_user_input_at = Some(Instant::now());
    assert!(
        !hook_is_idle_for_backoff(
            &session,
            false,
            zero(),
            zero(),
            PreviewCursorHover::NONE,
            None
        ),
        "recent pointer input keeps the folder probe's full-tick window alive"
    );

    let mut session = an_idle_session(now);
    session.last_keyboard_navigation_input_at = Some(Instant::now());
    assert!(
        !hook_is_idle_for_backoff(
            &session,
            false,
            zero(),
            zero(),
            PreviewCursorHover::NONE,
            None
        ),
        "recent keyboard navigation keeps the focus probe's window alive"
    );
}
