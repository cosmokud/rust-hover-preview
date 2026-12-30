//! Away memory flush: gives back the RAM caches a hover left behind once the run is away — the
//! `Performance → Memory → Respect Away Timer` row (`config.respect_away_timer`, default `true`).
//!
//! `Engine → Away Timer` (`config.afk_timer_seconds`) is the shared `Until away` clock: engines set
//! to `EngineIdle::Away` expire on it (`app::afk::engine_is_idle`) and, with this row on, so do
//! the caches. Budgeted caches (`Performance → Memory` limits in bytes, not time) plus the
//! preview thread's unbudgeted idle caches hold hovers nobody is there to make; the flush answers
//! the run-away half of that clock. WHY: a cache trimmed to a budget is still memory held for a
//! hover nobody is there to make.
//!
//! CONTRACT: at most one flush per away period (`FLUSHED_THIS_AWAY`, a per-process latch). Only
//! `flush_the_caches` spends it; `the_user_is_back` re-arms it from a tick where
//! `!app::afk::the_run_is_away()`. WHY: flushing every tick would keep the app busy all evening
//! for an already-empty cache.
//!
//! INVARIANT: nothing on screen is taken. `flush_the_caches` runs only when the tick found nothing
//! of ours on screen (`the_flush_is_owed`), the frame caches hand out `Arc` references the window
//! keeps, and `release_idle_surfaces`/`clear_idle_caches` re-check
//! `src/ui/preview_window.rs::nothing_is_on_screen_here` and skip otherwise. A process with
//! anything on screen (pinned, taskbar, bubble, detached window) flushes nothing and, while the
//! user stays away, keeps the owed flush latched: it fires on the first tick where that process is
//! empty. Each preview-loop process owns its own latch — a detached window's process never empties
//! while its pin is up, and a viewer begun after the flush starts with no caches held.

use std::sync::atomic::{AtomicBool, Ordering};

/// Whether this process has already flushed for the away period it is in.
///
/// One per process: caches are per process, so a viewer that became a detached window holds its
/// own, and in the single-process fallback (`src/main.rs` `two_processes`) the tray's own preview
/// thread holds its own while it draws hovers. A viewer begun after the flush starts with nothing
/// held, so the latch only concerns the process it lives in.
static FLUSHED_THIS_AWAY: AtomicBool = AtomicBool::new(false);

/// Whether the flush is owed: all four must hold — run `away`, row `respects_the_timer`, screen
/// empty (`!something_is_on_screen`), and not `already_flushed`.
///
/// CONTRACT:
/// - present user -> false (caches exist for the next hover);
/// - row off -> false (behaves as before the row existed);
/// - window up -> false now but keeps what it owes: still the same away period, and the first
///   empty tick of it flushes;
/// - period already flushed -> false (nothing held since).
///
/// WHY pure fn: testable without a tick that would need a window on screen.
pub(crate) fn the_away_flush_is_owed(
    away: bool,
    respects_the_timer: bool,
    something_is_on_screen: bool,
    already_flushed: bool,
) -> bool {
    away && respects_the_timer && !something_is_on_screen && !already_flushed
}

/// Whether this process owes the flush now, reading the run clock and config live.
///
/// `nothing_is_on_screen` is the caller's `nothing_of_ours_is_on_screen` (loop's
/// `nothing_is_on_screen && nothing_is_on_screen_here()` in `src/ui/preview_window/event_loop.rs`)
/// — the fuller answer, so a tick where `flush_the_memory_caches` would skip idle surfaces and
/// unbudgeted caches never spends the latch.
/// GOTCHA: the parameter is the positive empty-screen answer, while `the_away_flush_is_owed` takes
/// the inverted `something_is_on_screen` — it is negated here. Passing it straight through once
/// inverted the rule; regression test
/// `the_flush_is_owed_when_nothing_is_on_screen_and_not_while_a_window_is_up` (module `tests`).
/// `respect_away_timer` is read from `CONFIG` each call (WHY: a row clicked while away is honoured
/// on the next tick, not at the next start).
pub(crate) fn the_flush_is_owed(nothing_is_on_screen: bool) -> bool {
    let respects_the_timer = crate::CONFIG
        .lock()
        .map(|config| config.respect_away_timer)
        .unwrap_or(crate::config::config::DEFAULT_RESPECT_AWAY_TIMER);

    the_away_flush_is_owed(
        crate::app::afk::the_run_is_away(),
        respects_the_timer,
        !nothing_is_on_screen,
        FLUSHED_THIS_AWAY.load(Ordering::Acquire),
    )
}

/// Give back every held cache this flush covers, then mark the away period answered
/// (`FLUSHED_THIS_AWAY`).
///
/// INVARIANT: called only when `the_flush_is_owed` held (nothing of ours on screen). Frames on
/// screen are separate `Arc` references the window keeps, never taken; the called functions that
/// re-check `nothing_is_on_screen_here` are no-ops otherwise.
/// Scope:
/// - `src/ui/preview_window.rs::flush_the_memory_caches`: decoded stills (`clear_image_cache`),
///   pinned-picture walk run (`pin_index::forget`), drag scrub run (`pin_scrub::forget`), default
///   app names (`pin_model::clear_app_names`), preview thread's idle GDI/layered surfaces and
///   unbudgeted caches (`release_idle_surfaces`, `clear_idle_caches`);
/// - `src/others_cache.rs::flush`: the three `Others` groups — parsed documents (also listing
///   texts and syntax progress), archive listings, the ImageMagick developed picture;
/// - `src/formats/animation_frames.rs::clear_timelines`: walked frame runs/timings;
/// - safe metadata memos below, re-read lazily on the next hover: film probed geometry and stream
///   facts, measured boxes, heads and content-type answers, audio-only marks, playability answers,
///   sound track and gain memos (disk memo stays), audio seek memory (disk file stays), caption
///   compact facts, PDF/comic/EPS/project sizes, SVG measurements, font specimens, document folder
///   index and page sizes, text level metrics, ImageMagick developed sizes.
///
/// GOTCHA: refusal/failure/codec-probe tables are deliberately NOT flushed — losing them costs an
/// engine launch or a probe rather than a file read: `src/engines/imagemagick_render.rs::REFUSED`,
/// `src/engines/peazip_render.rs::REFUSED`, `src/engines/office_render/worker.rs::FAILURES`,
/// `src/formats/codecs.rs::PROBED_CODECS`, and the on-disk `.none` marks of
/// `src/engines/document_cache.rs` (only its in-memory folder index is cleared by `clear_index`).
/// The working set is trimmed last (`trim_the_working_set`).
pub(crate) fn flush_the_caches() {
    crate::ui::preview_window::flush_the_memory_caches();
    crate::others_cache::flush();
    crate::formats::animation_frames::clear_timelines();

    // Safe metadata memos below: answers re-read lazily from the file on the next hover. None is a
    // refusal, failure or codec-probe mark (those stay; see the GOTCHA above).
    crate::ui::preview_window::clear_video_geometry_cache();
    crate::ui::preview_window::clear_measured_boxes();
    crate::formats::head::clear_heads();
    crate::formats::content_type::clear_answers();
    crate::formats::audio_formats::clear_audio_only();
    crate::formats::metadata::clear_compact_facts();
    crate::readers::video_player::clear_playable();
    crate::readers::audio_track::clear_memos();
    crate::readers::audio_seek::clear_memory();
    crate::readers::pdf_preview::clear_page_caches();
    crate::readers::comic_preview::clear_dimensions();
    crate::readers::eps_image::clear_dimensions();
    crate::readers::project_image::clear_dimensions();
    crate::readers::svg_preview::clear_measurements();
    crate::readers::font_preview::clear_specimens();
    crate::engines::document_cache::clear_index();
    crate::engines::imagemagick_render::clear_developed_sizes();
    crate::text::text_paint::clear_level_metrics();

    // All held caches are gone; ask Windows to trim the working set so their pages go back now
    // instead of staying resident until the next hover touches them.
    crate::ui::preview_window::trim_the_working_set();

    FLUSHED_THIS_AWAY.store(true, Ordering::Release);
}

/// Re-arm the latch: the user is back, so this away period is over and the next one flushes again.
///
/// Called by the tick whenever `the_flush_is_owed` is false and `the_run_is_away` is false
/// (`src/ui/preview_window/event_loop.rs`), i.e. once activity is recorded within the timer.
pub(crate) fn the_user_is_back() {
    FLUSHED_THIS_AWAY.store(false, Ordering::Release);
}

#[cfg(test)]
mod tests {
    use super::*;

    /// CONTRACT: all four inputs must be true to owe the flush; any single false input denies it.
    #[test]
    fn the_flush_needs_the_timer_the_row_the_empty_screen_and_a_period_not_yet_answered() {
        assert!(the_away_flush_is_owed(true, true, false, false));

        for (away, respects, on_screen, flushed) in [
            (false, true, false, false),
            (true, false, false, false),
            (true, true, true, false),
            (true, true, false, true),
        ] {
            assert!(
                !the_away_flush_is_owed(away, respects, on_screen, flushed),
                "away={away}, respects={respects}, on_screen={on_screen}, flushed={flushed} \
                 owes no flush"
            );
        }
    }

    /// CONTRACT: a window up denies the flush but keeps what it owes; the tick that empties the
    /// screen in the same away period flushes. WHY: otherwise a folder's frames stay held all
    /// evening.
    #[test]
    fn a_window_that_is_up_owes_the_flush_when_it_goes() {
        assert!(!the_away_flush_is_owed(true, true, true, false));
        assert!(
            the_away_flush_is_owed(true, true, false, false),
            "and it is owed the moment the screen is empty"
        );
    }

    /// CONTRACT: `the_flush_is_owed` takes the positive `nothing_is_on_screen` answer; an away run
    /// is owed when empty and not owed while a window is up (regression guard for inversion).
    #[test]
    fn the_flush_is_owed_when_nothing_is_on_screen_and_not_while_a_window_is_up() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let saved = crate::CONFIG
            .lock()
            .ok()
            .map(|config| (config.afk_timer_seconds, config.respect_away_timer));
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.afk_timer_seconds = 60;
            config.respect_away_timer = true;
        }
        FLUSHED_THIS_AWAY.store(false, Ordering::Release);
        crate::app::afk::note_activity_at_tick_ms(
            crate::app::seam::tick_millis().saturating_sub(60_000),
        );

        assert!(
            the_flush_is_owed(true),
            "an away run with nothing on screen owes the flush"
        );
        assert!(
            !the_flush_is_owed(false),
            "a window that is up owes nothing while the flush is not due"
        );

        if let Ok(mut config) = crate::CONFIG.lock() {
            if let Some((timer, respects)) = saved {
                config.afk_timer_seconds = timer;
                config.respect_away_timer = respects;
            }
        }
        FLUSHED_THIS_AWAY.store(false, Ordering::Release);
        crate::app::afk::reset_activity_for_test();
    }

    /// CONTRACT: latch denies a second flush in the same away period; `the_user_is_back` re-arms
    /// the next one.
    #[test]
    fn one_flush_is_made_per_away_period() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        the_user_is_back();
        assert!(!FLUSHED_THIS_AWAY.load(Ordering::Acquire));

        FLUSHED_THIS_AWAY.store(true, Ordering::Release);
        assert!(
            !the_away_flush_is_owed(true, true, false, FLUSHED_THIS_AWAY.load(Ordering::Acquire)),
            "a period already answered owes nothing"
        );

        the_user_is_back();
        assert!(
            the_away_flush_is_owed(true, true, false, FLUSHED_THIS_AWAY.load(Ordering::Acquire)),
            "and a user who came back and left again owes the next one"
        );

        the_user_is_back();
    }

    /// INVARIANT: a tick with a window up does not consume the latch; the first empty tick flushes
    /// once and sets it; coming back re-arms the next period.
    #[test]
    fn the_latch_is_spent_only_when_the_empty_screen_allows_the_flush() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let saved = crate::CONFIG
            .lock()
            .ok()
            .map(|config| (config.afk_timer_seconds, config.respect_away_timer));
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.afk_timer_seconds = 60;
            config.respect_away_timer = true;
        }
        the_user_is_back();
        crate::app::afk::note_activity_at_tick_ms(
            crate::app::seam::tick_millis().saturating_sub(60_000),
        );

        assert!(
            !the_flush_is_owed(false),
            "a tick with a window on screen owes no flush"
        );
        assert!(
            !FLUSHED_THIS_AWAY.load(Ordering::Acquire),
            "and the latch is not consumed by that tick"
        );

        assert!(
            the_flush_is_owed(true),
            "the same away period still owes the flush once the screen is empty"
        );
        flush_the_caches();
        assert!(
            FLUSHED_THIS_AWAY.load(Ordering::Acquire),
            "the flush answers the away period"
        );
        assert!(
            !the_flush_is_owed(true),
            "so no second flush is made for the same period"
        );

        the_user_is_back();
        assert!(
            the_flush_is_owed(true),
            "a user who came back and left again owes the next flush"
        );

        if let Ok(mut config) = crate::CONFIG.lock() {
            if let Some((timer, respects)) = saved {
                config.afk_timer_seconds = timer;
                config.respect_away_timer = respects;
            }
        }
        the_user_is_back();
        crate::app::afk::reset_activity_for_test();
    }
}
