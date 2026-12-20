//! How long since the last hover, preview or pin activity, which is what bounds an engine set to
//! `Until away` — the `Engine → Away Timer` setting — and, for a user who asked for it, every
//! cache this app keeps in RAM.
//!
//! The clock is the last real hover/preview/pin event the run saw, kept in the run's own facts so
//! that the process that saw the event and the process that keeps an engine warm for it read one
//! number (see `seam::LAST_ACTIVITY_TICK_MS`). It is `GetTickCount64`'s milliseconds since the
//! machine started rather than an `Instant` because the two ends may be two processes, and rather
//! than the wall clock because an NTP or manual clock step must not make the run jump away or sit
//! present for hours; it is written by `note_activity` where a preview is shown, changed or taken
//! down — a preview that simply stands open stamps nothing, so the timer runs out over a window
//! left alone and the engines still drawing it are spared by their own guards.
//!
//! Nothing is written to disk and nothing outlives the run. A run starts with no activity
//! recorded, which answers as a user who is present rather than one who is away.

use std::sync::atomic::Ordering;
use std::time::Duration;

use crate::app::seam;
use crate::config::config::{EngineIdle, DEFAULT_AFK_TIMER_SECS};
use crate::CONFIG;

/// Note that the user has just hovered, previewed or pinned a file: the clock the away timer
/// counts from starts now.
pub(crate) fn note_activity() {
    seam::LAST_ACTIVITY_TICK_MS.store(seam::tick_millis(), Ordering::Release);
}

/// Whether the run has gone longer than `afk_timer_seconds` without hover/preview/pin activity.
///
/// The setting is read from the configuration each time rather than captured, so an edit applies
/// to engines that are already warm — the same reason the idle times are read live. A run that
/// has recorded no activity yet has not been away: `last == 0` answers `false`.
pub(crate) fn the_run_is_away() -> bool {
    until_away().is_some_and(|left| left.is_zero())
}

/// How long until the run has gone `afk_timer_seconds` without hover, preview or pin activity, or
/// `None` while no activity has been recorded yet: a fresh run is not away, and nothing starts the
/// clock until the first event does.
///
/// The setting is read from the configuration each time, so an edit applies at once.
pub(crate) fn until_away() -> Option<Duration> {
    let last = seam::LAST_ACTIVITY_TICK_MS.load(Ordering::Acquire);
    if last == 0 {
        return None;
    }

    let elapsed_ms = seam::tick_millis().saturating_sub(last);
    let timer_ms = timer_seconds().saturating_mul(1000);

    Some(Duration::from_millis(timer_ms.saturating_sub(elapsed_ms)))
}

/// The away timer's length as configured right now.
fn timer_seconds() -> u64 {
    CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap_or(DEFAULT_AFK_TIMER_SECS)
}

/// How long the away timer is, as a duration.
pub(crate) fn timer_duration() -> Duration {
    Duration::from_secs(timer_seconds())
}

/// Whether an engine kept under `idle` has been kept as long as that setting allows.
///
/// `Away` honours the away timer on both clocks: the run has gone the timer without hover,
/// preview or pin activity (`the_run_is_away`), or the engine itself has gone the timer without
/// drawing a page — a per-engine cap, so hovering unrelated files does not keep an engine warm
/// forever. `Seconds` and `Indefinite` keep their own answers (see `EngineIdle::has_expired`).
pub(crate) fn engine_is_idle(idle: EngineIdle, idle_for: Duration) -> bool {
    match idle {
        EngineIdle::Away => the_run_is_away() || idle_for >= timer_duration(),
        EngineIdle::Seconds(seconds) => idle_for >= Duration::from_secs(seconds),
        EngineIdle::Indefinite => false,
    }
}

#[cfg(test)]
/// Stand the activity clock at `ms` milliseconds on the machine's monotonic tick count, for tests
/// that need the away timer to have run out without sleeping.
pub(crate) fn note_activity_at_tick_ms(ms: u64) {
    seam::LAST_ACTIVITY_TICK_MS.store(ms, Ordering::Release);
}

#[cfg(test)]
/// Forget that any activity was recorded, the way a fresh run starts.
pub(crate) fn reset_activity_for_test() {
    seam::LAST_ACTIVITY_TICK_MS.store(0, Ordering::Release);
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A fresh run has recorded nothing and is not away; activity stamps the wall clock and brings
    /// it back; a backdated stamp makes it away.
    #[test]
    fn the_away_timer_counts_from_the_last_recorded_activity() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let timer = CONFIG
            .lock()
            .map(|config| config.afk_timer_seconds)
            .unwrap_or(DEFAULT_AFK_TIMER_SECS);
        if let Ok(mut config) = CONFIG.lock() {
            config.afk_timer_seconds = 60;
        }

        reset_activity_for_test();
        assert!(!the_run_is_away(), "a fresh run has not been away");

        note_activity();
        assert!(
            !the_run_is_away(),
            "activity just recorded is a user present"
        );

        note_activity_at_tick_ms(seam::tick_millis().saturating_sub(60_000));
        assert!(the_run_is_away(), "the timer has run out");

        note_activity_at_tick_ms(seam::tick_millis().saturating_sub(59_000));
        assert!(!the_run_is_away(), "and just inside it has not");

        if let Ok(mut config) = CONFIG.lock() {
            config.afk_timer_seconds = timer;
        }
        reset_activity_for_test();
    }

    /// Under `Away`, an engine is let go once it has itself gone the away timer without a page
    /// even while the user is present, while `Seconds` and `Indefinite` keep their own answers.
    #[test]
    fn away_caps_the_engines_own_idle_time_while_the_user_is_present() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let timer = CONFIG
            .lock()
            .map(|config| config.afk_timer_seconds)
            .unwrap_or(DEFAULT_AFK_TIMER_SECS);
        if let Ok(mut config) = CONFIG.lock() {
            config.afk_timer_seconds = 60;
        }

        note_activity();
        assert!(!engine_is_idle(EngineIdle::Away, Duration::from_secs(59)));
        assert!(engine_is_idle(EngineIdle::Away, Duration::from_secs(60)));

        note_activity_at_tick_ms(seam::tick_millis().saturating_sub(60_000));
        assert!(engine_is_idle(EngineIdle::Away, Duration::ZERO));

        assert!(engine_is_idle(
            EngineIdle::Seconds(30),
            Duration::from_secs(30)
        ));
        assert!(!engine_is_idle(
            EngineIdle::Seconds(30),
            Duration::from_secs(29)
        ));
        assert!(!engine_is_idle(
            EngineIdle::Indefinite,
            Duration::from_secs(365 * 24 * 60 * 60)
        ));

        if let Ok(mut config) = CONFIG.lock() {
            config.afk_timer_seconds = timer;
        }
        reset_activity_for_test();
    }
}
