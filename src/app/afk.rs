//! How long since the last hover, preview or pin activity, which is what bounds an engine set to
//! `Until away` — the `Engine → Away Timer` setting — and, for a user who asked for it, every
//! cache this app keeps in RAM.
//!
//! The clock is the last real hover/preview/pin event the run saw, kept in the run's own facts so
//! that the process that saw the event and the process that keeps an engine warm for it read one
//! number (see `seam::LAST_ACTIVITY_UNIX_MS`). It is a wall clock rather than an `Instant` because
//! the two ends may be two processes; it is written by `note_activity` where a preview is shown,
//! changed or taken down — a preview that simply stands open stamps nothing, so the timer runs
//! out over a window left alone and the engines still drawing it are spared by their own guards.
//!
//! Nothing is written to disk and nothing outlives the run. A run starts with no activity
//! recorded, which answers as a user who is present rather than one who is away.

use std::sync::atomic::Ordering;

use crate::app::seam;
use crate::config::config::DEFAULT_AFK_TIMER_SECS;
use crate::CONFIG;

/// Note that the user has just hovered, previewed or pinned a file: the clock the away timer
/// counts from starts now.
pub(crate) fn note_activity() {
    seam::LAST_ACTIVITY_UNIX_MS.store(seam::unix_millis(), Ordering::Release);
}

/// Whether the run has gone longer than `afk_timer_seconds` without hover/preview/pin activity.
///
/// The setting is read from the configuration each time rather than captured, so an edit applies
/// to engines that are already warm — the same reason the idle times are read live. A run that
/// has recorded no activity yet has not been away: `last == 0` answers `false`.
pub(crate) fn the_run_is_away() -> bool {
    let last = seam::LAST_ACTIVITY_UNIX_MS.load(Ordering::Acquire);
    if last == 0 {
        return false;
    }

    let seconds = CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap_or(DEFAULT_AFK_TIMER_SECS);

    seam::unix_millis().saturating_sub(last) >= seconds.saturating_mul(1000)
}

#[cfg(test)]
/// Stand the activity clock at `ms` milliseconds since the epoch, for tests that need the away
/// timer to have run out without sleeping.
pub(crate) fn note_activity_at_unix_ms(ms: u64) {
    seam::LAST_ACTIVITY_UNIX_MS.store(ms, Ordering::Release);
}

#[cfg(test)]
/// Forget that any activity was recorded, the way a fresh run starts.
pub(crate) fn reset_activity_for_test() {
    seam::LAST_ACTIVITY_UNIX_MS.store(0, Ordering::Release);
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

        note_activity_at_unix_ms(seam::unix_millis().saturating_sub(60_000));
        assert!(the_run_is_away(), "the timer has run out");

        note_activity_at_unix_ms(seam::unix_millis().saturating_sub(59_000));
        assert!(!the_run_is_away(), "and just inside it has not");

        if let Ok(mut config) = CONFIG.lock() {
            config.afk_timer_seconds = timer;
        }
        reset_activity_for_test();
    }
}
