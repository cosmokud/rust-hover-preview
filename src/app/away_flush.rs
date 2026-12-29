//! Giving back what a sweep of a folder left in memory, once the user has been away long enough —
//! the `Performance → Memory → Respect Away Timer` row.
//!
//! **`Engine → Away Timer` was a rule about processes and is now a rule about memory too.** An
//! engine set to `Until away` is a process let go once the run has gone that long without hover,
//! preview or pin activity (`app::afk`), which is the app deciding it is no longer being used. The
//! caches a hover leaves behind are the other half of that: a decoded frame, a run of an animation,
//! a parsed page, an archive's listing are all held for a hover nobody is there to make, and every
//! one of them is bounded by a budget under `Memory` that says how much may be held — not how
//! long. With this row on, the same moment the engines are let go is the one those caches are
//! given back at.
//!
//! **It fires once per away period and not on every tick.** What it is for is a machine left alone:
//! nothing accumulates while nobody is at the keyboard, so the flush that matters is the first, and
//! the latch is re-armed the moment activity is recorded again. A flush on every look would be the
//! app doing work for the whole of an evening to keep a cache that is already empty.
//!
//! **Nothing on screen is ever taken by it.** A window of this app's that is up — pinned, minimized
//! into the taskbar, put away as a bubble, or detached into a process of its own — is a window its
//! process keeps drawing, and what it is drawing is held by the window rather than by these caches;
//! but a window that is *open* is also a window the user can come back to in a second, and the
//! frames it may be shown next are the ones this would take. So a process with anything on screen
//! flushes nothing, and — because the user is still away — keeps the flush it owed rather than
//! losing it: the latch lives in the process that holds the clock, and the flush is made on the
//! first tick after that process is empty.
//!
//! The predicate is a function of its own rather than an `if` inside the tick for the reason this
//! app writes every such rule down: a rule about what may be given back can only be tested by
//! giving something back, and the ticks that would test it are the ones with a window on screen.

use std::sync::atomic::{AtomicBool, Ordering};

/// Whether this process has already flushed for the away period it is in.
///
/// One per process, because one per process is what flushes: a viewer that has become a window of
/// its own holds its own caches, and the tray's own preview thread holds its own while it draws the
/// hovers. A viewer begun *after* the flush starts with nothing held, so the latch is only ever
/// about the one process it lives in.
static FLUSHED_THIS_AWAY: AtomicBool = AtomicBool::new(false);

/// Whether a process that is `away`, asks for the flush (`respects_the_timer`), has nothing on
/// screen (`something_is_on_screen`) and has not yet flushed for this away period owes the flush.
///
/// Four answers, and each of them is one road out:
///
/// * a user who is present owes nothing — the whole of what a cache is for is the next hover;
/// * a row turned off owes nothing, which is what makes this the same app it was before the row
///   existed;
/// * a window that is up owes nothing *and keeps what it owes*, because the away period is still
///   the one it is in and the first empty tick of it is still to come;
/// * and a period that has already been flushed for owes nothing, because nothing has been held
///   since.
pub(crate) fn the_away_flush_is_owed(
    away: bool,
    respects_the_timer: bool,
    something_is_on_screen: bool,
    already_flushed: bool,
) -> bool {
    away && respects_the_timer && !something_is_on_screen && !already_flushed
}

/// Whether this process owes the flush now, asked of the run's own away clock and the file
/// (see `the_away_flush_is_owed`).
///
/// `nothing_is_on_screen` is the loop's own answer that no window, hover, media or preview
/// surface of this process is showing anything — the moment a flush is owed. It is the fuller
/// answer (`nothing_of_ours_is_on_screen`), so a tick where `flush_the_memory_caches` would skip
/// the idle surfaces and unbudgeted caches is not a tick that spends the latch. It is not named
/// for what the predicate takes because the tick has always spoken of the empty screen: passing
/// it straight through as `something_is_on_screen` inverted the rule, and a process with nothing
/// on screen then owed nothing while a process drawing a window flushed (see
/// `the_flush_is_owed_when_nothing_is_on_screen_and_not_while_a_window_is_up` in the tests).
///
/// The setting is read from the configuration each time rather than captured, the way every budget
/// and idle time here is: a row clicked while the machine is away is honoured on the next tick
/// rather than at the next start.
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

/// Give back every cache this flush is about, and note that this away period has been answered.
///
/// What is given back is everything under `Performance → Memory` that is *held* rather than being
/// drawn: the decoded stills, the run a pinned picture was walked into and the one a drag is
/// kept in, the timings of a picture that plays, the preview thread's idle surfaces and unbudgeted
/// caches, and the three caches under `Others`. The process's working set is trimmed once they
/// are gone.
///
/// **The safe metadata memos are given back too**, since no window is on screen and the next hover
/// reads them again lazily: a film's probed geometry and stream facts, measured boxes, a file's
/// head and content-type answer, the audio-only marks, playability answers, the sound track and
/// gain memos (their disk entry stays), the audio seek memory (its disk file stays), the compact
/// facts for captions, the PDF/comic/EPS/project sizes, SVG measurements, font specimens, the
/// document folder index and page sizes, the default app names, the text level metrics, and the
/// image converter's developed sizes. The refusal, failure and codec-probe tables are deliberately
/// kept: they are the one thing here whose loss costs an engine launch or a probe rather than a
/// read.
pub(crate) fn flush_the_caches() {
    crate::ui::preview_window::flush_the_memory_caches();
    crate::others_cache::flush();
    crate::formats::animation_frames::clear_timelines();

    // The safe metadata memos are caches of answers read from the file again on the next hover;
    // none is a refusal or a failed-probe mark (see the note above).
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

    // Everything held has been given back, and the preview thread's own surfaces and unbudgeted
    // caches are gone with it; asking the system to trim the working set hands the pages they
    // were using back now rather than leaving them resident until the next hover touches them.
    crate::ui::preview_window::trim_the_working_set();

    FLUSHED_THIS_AWAY.store(true, Ordering::Release);
}

/// Note that a flush is owed again — which is what a user coming back is.
///
/// Called from the tick that finds the user present again: the away period is over, whatever it
/// answered has been spent, and the next one is a flush of its own.
pub(crate) fn the_user_is_back() {
    FLUSHED_THIS_AWAY.store(false, Ordering::Release);
}

#[cfg(test)]
mod tests {
    use super::*;

    /// **All four answers are needed for the flush to be owed**, and each of them on its own is
    /// enough to say it is not — which is the whole of what the row means.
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

    /// **A window that is up keeps the flush it owes rather than losing it.** The user is still
    /// away, so the period is still the one this process is in: the tick that takes the window
    /// down is the one that flushes, and a process that answered "nothing to do" because the
    /// screen was not empty would go on holding a folder's worth of frames for the evening.
    #[test]
    fn a_window_that_is_up_owes_the_flush_when_it_goes() {
        assert!(!the_away_flush_is_owed(true, true, true, false));
        assert!(
            the_away_flush_is_owed(true, true, false, false),
            "and it is owed the moment the screen is empty"
        );
    }

    /// **The loop's answer is the empty screen, and it reaches the predicate un-inverted.** The
    /// tick passes what it computed — `nothing_is_on_screen` — and the flush is owed at that
    /// moment and not while a window of this process is up.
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

    /// **One flush per away period**, which is what the latch is: a period already answered owes
    /// nothing more until the user comes back and leaves again.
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

    /// **The latch is spent only by a tick that could actually flush**: a window still on screen
    /// answers nothing and keeps the flush it owes, so the first empty tick of the same away
    /// period is the one that flushes once, and a user who comes back re-arms the next period.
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
