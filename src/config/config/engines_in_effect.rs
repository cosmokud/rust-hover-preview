//! Latched preview engine choices: read at the start of each preview build (`latch_engines`) and
//! reused for that preview's lifetime.
//!
//! Tray rows change the settings without rebuilding the on-screen preview: `Engine → Video
//! Engine` (`src/shell/tray/commands/setters.rs::set_video_engine`), its `Fallback` switch
//! (`src/shell/tray/commands/toggles.rs::toggle_video_engine_fallback`), `Engine → Office Engine`
//! (`src/shell/tray/commands/setters.rs::set_office_engine`; also posts
//! `PreviewMessage::StopEngines` when the choice is not Microsoft Office) and Office `Fallback`
//! (`src/shell/tray/commands/setters.rs::set_office_fallback`).
//! WHY: the router and page engine used to re-read the live setting on every resize, maximize,
//! seek, transport key or step, so a playing film switched engines mid-pass and a page was asked
//! of an engine that never saw its document.
//!
//! `src/ui/preview_window/event_loop.rs` calls
//! `src/ui/preview_window/video_hw.rs::latch_engines_for_the_preview` at the two places a file is
//! built anew: a hover (`PreviewMessage::Show` / `ShowKeyboard`) and a pin pick whose path
//! differs from `pinned_path()`. A pin promoted from a hover adopts the hover's player and frame,
//! so the latched choices stay in effect. Every later question about the file on screen reads
//! [`video_engine_in_effect`], [`office_engine_in_effect`] or [`office_fallback_in_effect`].

use std::sync::Mutex;

use super::defaults::{
    DEFAULT_OFFICE_ENGINE, DEFAULT_OFFICE_FALLBACK, DEFAULT_VIDEO_ENGINE,
    DEFAULT_VIDEO_ENGINE_FALLBACK,
};
use super::setting_types::{OfficeEngine, OfficeFallback, VideoEngine};
use crate::CONFIG;

/// Snapshot of the four engine-choice settings, read together under the `CONFIG` lock.
#[derive(Clone, Copy)]
struct Engines {
    video: VideoEngine,
    /// Whether an explicit video choice falls through to the engines under it.
    /// Half of the video choice: `src/ui/preview_window/video_hw.rs::resolve_video_engine` takes
    /// `(video, fallback)` together, and `read` reports either changing as a move.
    fallback: bool,
    office: OfficeEngine,
    /// Engine asked when the chosen Office engine cannot read the document at all (not when it
    /// reads and then fails; see `src/formats/office_formats.rs::OfficeEngine::for_document`).
    /// Half of the Office choice: page resolution uses `office` and this together, so changing
    /// either changes which engine drew the page.
    office_fallback: OfficeFallback,
}

/// Last choices read by `latch_engines`; `None` until the first preview build. Process-wide
/// because only one preview is on screen at a time:
/// `src/ui/preview_window/requests.rs::show_preview` and `show_preview_keyboard` refuse a hover
/// while a pin is up.
static IN_EFFECT: Mutex<Option<Engines>> = Mutex::new(None);

/// Re-read the engine choices for an about-to-be-built preview and return whether the video
/// choice (`video` or `fallback`) moved since the previous latch; the first latch returns `false`.
///
/// CONTRACT: `src/ui/preview_window/video_hw.rs::latch_engines_for_the_preview` clears the video
/// geometry probe cache (`src/ui/preview_window/video_probe.rs::forget_video_geometry`) when this
/// returns `true`, because geometry probed under the previous video choice does not place the new
/// preview. The cache is dropped at the latch, not at the tray row, so the preview still on
/// screen keeps the geometry it was built under.
/// GOTCHA: `office` / `office_fallback` changes never set the returned flag.
/// GOTCHA: poisoned `IN_EFFECT` lock returns `false` and leaves the latched choices unchanged;
/// poisoned `CONFIG` lock makes `configured` supply the defaults instead.
pub fn latch_engines() -> bool {
    let configured = configured();

    match IN_EFFECT.lock() {
        Ok(mut held) => read(&mut held, configured),
        Err(_) => false,
    }
}

/// `(video, fallback)` in effect for the current preview: latched choices once a preview has
/// begun, otherwise the live configuration.
/// XREF: `src/ui/preview_window/video_hw.rs::engine_choice`.
pub fn video_engine_in_effect() -> (VideoEngine, bool) {
    let in_effect = looked_up(held(), configured());

    (in_effect.video, in_effect.fallback)
}

/// Office engine in effect for the current preview.
/// XREF: `src/formats/office_formats.rs::page_engine` (combines this with
/// `office_fallback_in_effect`).
pub fn office_engine_in_effect() -> OfficeEngine {
    looked_up(held(), configured()).office
}

/// Office fallback in effect for the current preview; consulted only when the chosen engine
/// cannot read the document at all.
pub fn office_fallback_in_effect() -> OfficeFallback {
    looked_up(held(), configured()).office_fallback
}

/// Latched choices win once a preview has begun; before that (`held == None`, including a poisoned
/// `IN_EFFECT` lock) callers get the live configuration: tray rows, standalone probes, or a
/// process that has shown nothing.
fn looked_up(held: Option<Engines>, configured: Engines) -> Engines {
    held.unwrap_or(configured)
}

/// Store `chosen` as the choices in effect and report whether the video choice moved.
/// CONTRACT: first read (`*held == None`) returns `false`; changes to `office` or
/// `office_fallback` never return `true` (only `video` and `fallback` matter to the geometry
/// cache).
fn read(held: &mut Option<Engines>, chosen: Engines) -> bool {
    let moved = held.is_some_and(|previous| {
        previous.video != chosen.video || previous.fallback != chosen.fallback
    });

    *held = Some(chosen);
    moved
}

/// Latched choices, or `None` before the first latch or on a poisoned `IN_EFFECT` lock.
fn held() -> Option<Engines> {
    IN_EFFECT.lock().ok().and_then(|held| *held)
}

/// Engine choices currently in `CONFIG`, or the `defaults` constants if the `CONFIG` lock is
/// poisoned.
fn configured() -> Engines {
    CONFIG
        .lock()
        .map(|config| Engines {
            video: config.video_engine,
            fallback: config.video_engine_fallback,
            office: config.office_engine,
            office_fallback: config.office_fallback,
        })
        .unwrap_or(Engines {
            video: DEFAULT_VIDEO_ENGINE,
            fallback: DEFAULT_VIDEO_ENGINE_FALLBACK,
            office: DEFAULT_OFFICE_ENGINE,
            office_fallback: DEFAULT_OFFICE_FALLBACK,
        })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn eng(video: VideoEngine, fallback: bool, office: OfficeEngine) -> Engines {
        Engines {
            video,
            fallback,
            office,
            office_fallback: OfficeFallback::Best,
        }
    }

    /// Tests the two pure rules: `looked_up` precedence and `read` move detection (no `CONFIG`
    /// needed).
    #[test]
    fn a_preview_is_begun_under_the_choices_read_then_and_kept_under_them() {
        let begun = eng(VideoEngine::Native, true, OfficeEngine::MicrosoftOffice);
        let moved = eng(VideoEngine::Mpv, false, OfficeEngine::LibreOffice);
        let mut held = None;

        assert_eq!(
            looked_up(held, moved).video,
            VideoEngine::Mpv,
            "no preview has begun, so the configuration's own choice answers"
        );

        assert!(
            !read(&mut held, begun),
            "a first read has nothing behind it to have moved from"
        );
        assert_eq!(
            looked_up(held, moved).video,
            VideoEngine::Native,
            "a preview is up, so the choice it was begun with answers however the \
             configuration has moved since"
        );
        assert_eq!(looked_up(held, moved).office, OfficeEngine::MicrosoftOffice);

        assert!(
            !read(&mut held, begun),
            "the same choices read again are not a move, so no probed geometry is given up"
        );
        assert!(
            read(&mut held, eng(begun.video, !begun.fallback, begun.office)),
            "the fall-back switch is half of the video choice"
        );
        assert!(
            !read(
                &mut held,
                eng(begun.video, !begun.fallback, OfficeEngine::LibreOffice)
            ),
            "and the Office choice is nothing the film's side has to act on"
        );
        assert_eq!(
            looked_up(held, moved).office,
            OfficeEngine::LibreOffice,
            "a look is answered with the choices in effect, whatever they are"
        );
    }
}
