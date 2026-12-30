//! Away clock: time since the run's last hover/preview/pin activity. Bounds `Until away` engines
//! (`Engine → Away Timer`, `config.afk_timer_seconds`) and, with `config.respect_away_timer` on,
//! the RAM caches given back by `app::away_flush`.
//!
//! INVARIANT: the clock lives in the run's shared facts (`crate::app::seam::LAST_ACTIVITY_TICK_MS`,
//! a `RunFact<AtomicU64>`), so the process that sees activity and the process keeping an engine
//! warm read one value. UNIT: `GetTickCount64` ms since machine start — monotonic, unlike
//! `Instant`, across processes, and immune to wall-clock steps (WHY: an NTP/manual clock change
//! must not make the run jump away or stay present for hours).
//! GOTCHA: `note_activity` stamps only on preview/pin show, change or hide (never while a preview
//! just stands open), so the timer runs out over an untouched window; engines whose family that
//! window still shows are spared by their own on-screen guards
//! (`src/engines/office_render/engines.rs::the_engine_is_idle`,
//! `src/engines/libreoffice_render.rs::the_kept_engine_is_let_go`).
//!
//! Not persisted: nothing outlives the run. A fresh run has `0` (no activity recorded) and answers
//! as a present user (`until_away` -> `None`), never as away.

use std::sync::atomic::Ordering;
use std::time::Duration;

use crate::app::seam;
use crate::config::config::{EngineIdle, DEFAULT_AFK_TIMER_SECS};
use crate::CONFIG;

/// Stamp the away clock with now (`GetTickCount64` ms): a hover/preview/pin was shown, changed or
/// taken down.
pub(crate) fn note_activity() {
    seam::LAST_ACTIVITY_TICK_MS.store(seam::tick_millis(), Ordering::Release);
}

/// Whether the run has gone longer than `afk_timer_seconds` without hover/preview/pin activity.
///
/// CONTRACT: no activity recorded yet (`last == 0`) answers `false` — a fresh run is present, not
/// away. `afk_timer_seconds` is read live from `CONFIG` each call (WHY: an edit applies to engines
/// already warm), the same as every idle time.
pub(crate) fn the_run_is_away() -> bool {
    until_away().is_some_and(|left| left.is_zero())
}

/// Time left until the run is away (`afk_timer_seconds` since last activity), or `None` while no
/// activity has been recorded yet (fresh run: clock never started).
///
/// CONTRACT: `Some(0)` once elapsed >= timer (never negative/panic).
/// UNIT: ms; `saturating_sub`/`saturating_mul` guard overflow and a stored tick ahead of `now`.
/// Setting is read live from `CONFIG` each call.
pub(crate) fn until_away() -> Option<Duration> {
    let last = seam::LAST_ACTIVITY_TICK_MS.load(Ordering::Acquire);
    if last == 0 {
        return None;
    }

    let elapsed_ms = seam::tick_millis().saturating_sub(last);
    let timer_ms = timer_seconds().saturating_mul(1000);

    Some(Duration::from_millis(timer_ms.saturating_sub(elapsed_ms)))
}

/// `afk_timer_seconds` from `CONFIG` now; `DEFAULT_AFK_TIMER_SECS` (60) if the lock is poisoned.
/// UNIT: seconds (loaded value clamped `0..=86400` by
/// `src/config/config/setting_types.rs::sanitize_afk_timer_secs`).
fn timer_seconds() -> u64 {
    CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap_or(DEFAULT_AFK_TIMER_SECS)
}

/// The away timer's current length as a `Duration`.
pub(crate) fn timer_duration() -> Duration {
    Duration::from_secs(timer_seconds())
}

/// Whether an engine kept under `idle` has been kept as long as that setting allows.
///
/// CONTRACT: `Away` expires on either clock — run away (`the_run_is_away`) OR this engine's own
/// `idle_for >= timer_duration()` (per-engine cap; WHY: hovering unrelated files must not keep an
/// engine warm forever). `Seconds(n)` expires at `idle_for >= n`; `Indefinite` never.
/// GOTCHA: `src/config/config/setting_types.rs::EngineIdle::has_expired` checks only the run clock
/// for `Away`; production reaping calls this function and then adds its own on-screen family guard.
pub(crate) fn engine_is_idle(idle: EngineIdle, idle_for: Duration) -> bool {
    match idle {
        EngineIdle::Away => the_run_is_away() || idle_for >= timer_duration(),
        EngineIdle::Seconds(seconds) => idle_for >= Duration::from_secs(seconds),
        EngineIdle::Indefinite => false,
    }
}

#[cfg(test)]
/// Test-only: set the activity clock to `ms` on the `GetTickCount64` timeline, e.g. a backdated
/// stamp to make the run away without sleeping.
pub(crate) fn note_activity_at_tick_ms(ms: u64) {
    seam::LAST_ACTIVITY_TICK_MS.store(ms, Ordering::Release);
}

#[cfg(test)]
/// Test-only: store `0` — no activity recorded, the way a fresh run starts.
pub(crate) fn reset_activity_for_test() {
    seam::LAST_ACTIVITY_TICK_MS.store(0, Ordering::Release);
}

#[cfg(test)]
mod tests {
    use super::*;

    /// CONTRACT: fresh run (`0`) is not away; `note_activity` stamps now (present); a stamp at
    /// `now - timer` is away (boundary >=), one at `now - (timer - 1)` is not.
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

    /// CONTRACT: with the user present, `Away` expires at `idle_for >= timer` (59s no, 60s yes);
    /// once the run is away it expires even at `Duration::ZERO`; `Seconds(30)` at 30s yes / 29s no;
    /// `Indefinite` never.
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
