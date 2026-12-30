//! Detach: the standing pin becomes a standalone window of this process instead of a tray pin.
//! Entry points — caption Detach button (`src/ui/preview_window/pin_input.rs`), `Detach Window`
//! row in both pin menus (`src/ui/preview_window/pin_menu.rs`,
//! `src/ui/preview_window/pin_bubble.rs`), sound card button — funnel into
//! [`detach_the_pinned_window`].
//!
//! INVARIANT: nothing is reopened (file, player, sound position are already in hand). Publishes
//! seam facts (pinned path `None`, `PIN_UP` false, `PIN_FOLLOWS_THE_LISTING` false), sends
//! `src/app/seam.rs::TrayMessage::ViewerDetached(pid)` so
//! `src/app/viewer.rs::another_viewer_is_owed` records this pid and spawns a replacement hover
//! viewer, and remembers inherited always-on-top/volume levels; atomics + one seam message only.
//!
//! WHY caches are dropped: a detached window is never empty, so idle-surface release and the away
//! flush never run (`src/ui/preview_window.rs::nothing_is_on_screen_here`). `clear_image_cache`
//! and `src/others_cache.rs::flush` free hover-only caches; the on-screen frame lives in the
//! media's `Arc`.
//!
//! Old `--detach` leftovers (hand-off, box, sound second) live until that road's deletion
//! (`src/app/detach.rs`).

use std::sync::atomic::Ordering;

use super::pin_window::{pin_state, PIN_UP};

/// Detach the standing pin into a standalone window of this process: clear tray pin state
/// (`PIN_UP`, pinned path, `PIN_FOLLOWS_THE_LISTING`), send `ViewerDetached` so the tray spawns a
/// replacement hover viewer, remember inherited always-on-top/volume levels, release hover caches.
///
/// CONTRACT: no-op when already detached, when no pin stands, or when no seam viewer block is
/// free for the replacement (`src/app/seam.rs::a_block_can_be_had`); the pin then stays a pin.
pub(super) fn detach_the_pinned_window() {
    // Already a window of its own (every road's chrome draws the button disabled), or no pin to
    // detach — every road may arrive after the pin it was drawn for has gone.
    if crate::app::detach::is_detached() || !a_pin_is_standing() {
        return;
    }

    // INVARIANT: this viewer keeps its seam block, so the replacement hover viewer needs a free
    // one; with none free, hovers queue into a ring with no reader. Refuse before the flip: the
    // pin stays a pin and hovers keep working (`src/app/seam.rs::SEAM_VIEWERS`,
    // `src/app/seam.rs::SeamFacts::a_block_can_be_had`). Trade-off: no block reserved — a block
    // claimed before the tray's spawn only costs the replacement, retried on a later hover.
    if !crate::app::seam::a_block_can_be_had() {
        if std::env::var_os("RHP_SEAM_TRACE").is_some() {
            eprintln!("seam: no block for the window this pin would become; it stays a pin");
        }

        return;
    }

    // ORDER: `ViewerDetached` before the flip (`this_window_is_its_own`): the tray records this
    // pid and spawns a replacement; after the flip this process leaves the preview ring
    // (`src/app/seam.rs::the_preview_ring_is_ours`).
    crate::app::seam::send_tray(crate::app::seam::TrayMessage::ViewerDetached(
        std::process::id(),
    ));

    // Clear the tray's copies so hovers are admitted again over a window that keeps standing:
    // no pinned path, no pin. `PIN_UP` is stored directly, not via
    // `src/ui/preview_window/pin_window.rs::publish_pin_up(false)` — that would also clear
    // `PIN_UP_HERE` (`src/ui/preview_window/requests.rs::pinned`), which stays true.
    crate::app::seam::publish_the_pinned_path(None);
    PIN_UP.store(false, Ordering::Release);
    // Publish `PIN_FOLLOWS_THE_LISTING` false before the flip, so a press tick between detach
    // and the next tick cannot read old `true` (`src/app/seam.rs`).
    crate::app::seam::publish_the_pin_follows_the_listing(false);

    // ORDER: read and remember always-on-top BEFORE the flip;
    // `src/ui/preview_window/pin_lifecycle.rs::pin_always_on_top_for` then returns this value
    // while `pin_always_on_top_affect_detached_window` (`Shared Across Windows`) is off, so the
    // window keeps the band it had (`src/app/detach.rs::this_window_is_its_own`).
    let inherited = super::pin_lifecycle::pin_always_on_top();
    crate::app::detach::remember_the_detached_windows_always_on_top(inherited);
    // Seed this window's per-kind volumes before the flip
    // (`src/ui/preview_window/pin_chrome_layout.rs::pin_level_for`: standing pin's level for its
    // kind, setting or kept pin level for the other). After it, `detached_volume` wins in
    // `current_audio_volume`/`current_video_volume` and the window's knobs write
    // `remember_the_detached_windows_level`, not shared config (`src/app/detach.rs::detached_volume`).
    let standing = pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.volume));
    let video = super::pin_chrome_layout::pin_level_for(standing, false);
    let audio = super::pin_chrome_layout::pin_level_for(standing, true);
    crate::app::detach::remember_the_detached_windows_volume(video, audio);
    crate::app::detach::this_window_is_its_own();

    // Hover-only caches die with the viewer role: `clear_image_cache` drops cache references
    // only, the on-screen frame lives in the media's `Arc` (`src/ui/preview_window/image_cache.rs`);
    // `src/others_cache.rs::flush` drops parsed documents/listings as on away flush.
    crate::ui::preview_window::clear_image_cache();
    crate::others_cache::flush();
}

/// Whether a pin stands on this screen, from `PIN_STATE` rather than either published copy
/// (`PIN_UP`/`PIN_UP_HERE` answer the chrome's question; this is the detach road's own).
fn a_pin_is_standing() -> bool {
    pin_state().is_some_and(|state| state.pin().is_some())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ui::preview_window::pin_model::PinnedPreview;
    use crate::ui::preview_window::pin_window::{end_pin, install, Reason, RecordedPinWindow};
    use crate::ui::preview_window::tests::the_room_to_itself;
    use std::path::PathBuf;

    /// Test guard: `DETACHED_HERE` is process-lifetime in production; reset on drop (also on
    /// panic) so later tests see a non-detached process (`src/app/detach.rs::forget_this_window_is_its_own`).
    struct AWindowOfItsOwnNoLonger;

    impl Drop for AWindowOfItsOwnNoLonger {
        fn drop(&mut self) {
            crate::app::detach::forget_this_window_is_its_own();
        }
    }

    #[test]
    fn detaching_makes_the_pin_a_window_of_its_own_and_tells_the_tray_to_begin_another() {
        let _room = the_room_to_itself();

        let mut pin = PinnedPreview::for_test();
        pin.path = PathBuf::from("sound.flac");
        install(pin);
        assert!(
            crate::app::seam::the_pin_is_up(),
            "a pin the tray can drive is up to begin with"
        );
        assert_eq!(
            crate::app::seam::pinned_path(),
            Some(PathBuf::from("sound.flac")),
            "and the tray knows the file a click would be sent to"
        );

        detach_the_pinned_window();
        let _flipped = AWindowOfItsOwnNoLonger;
        let told = crate::app::seam::take_tray_messages();

        // `ViewerDetached` carries this pid: the tray records it as the detached window and spawns
        // a replacement serving viewer.
        assert!(
            told.iter().any(|message| matches!(
                message,
                crate::app::seam::TrayMessage::ViewerDetached(pid) if *pid == std::process::id()
            )),
            "the tray is told which viewer has left: {} notices",
            told.len()
        );
        assert!(
            crate::app::detach::is_detached(),
            "and every press the chrome draws from here on reads the window as one of its own"
        );

        // Tray copies are cleared (no pin, no pinned path) while the window still stands:
        // `src/ui/preview_window/requests.rs::pinned` reads `PIN_UP_HERE`; state still holds pin/path.
        assert!(
            !crate::app::seam::the_pin_is_up(),
            "the tray has no pin any more"
        );
        assert_eq!(
            crate::app::seam::pinned_path(),
            None,
            "and no file to send to"
        );
        assert!(
            super::super::requests::pinned(),
            "while the window itself stands: nothing was taken down"
        );
        assert_eq!(
            pin_state().and_then(|state| state.pin().map(|pin| pin.path.clone())),
            Some(PathBuf::from("sound.flac")),
            "and nothing was read again: the window is still on the file it was showing"
        );

        // `is_detached()` disables every detach road: caption mark
        // (`src/ui/preview_window/paint.rs::pinned_paint`), menus (`pin_menu`, `pin_bubble`), sound
        // card button (`src/ui/preview_window/pin_lifecycle.rs::pinned_audio_chrome`).
        assert_eq!(
            super::super::paint::pinned_paint().map(|paint| paint.detachable),
            Some(false),
            "the caption draws the detach mark as one a window of its own has spent"
        );
        let rows = super::super::pin_menu::menu_rows(crate::app::detach::is_detached());
        assert!(
            rows[row_at(&rows, "Detach Window")].disabled,
            "the card's menu keeps the row it has always listed, and asks it as one spent"
        );
        let bubble = super::super::pin_bubble::bubble_menu_chrome_rows(
            Some(super::super::media_types::MediaType::Audio),
            false,
            false,
            true,
            false,
            crate::app::detach::is_detached(),
        );
        assert!(
            bubble[row_at(&bubble, "Detach Window")].disabled,
            "and so does the menu a standing window and a bubble share"
        );
        assert_eq!(
            super::super::pin_lifecycle::pinned_audio_chrome(None).map(|chrome| chrome.detached),
            Some(true),
            "and the sound card's own button says it in its own place"
        );

        // `end_pin` still ends this window (`pinned()` false) without publishing a tray pin.
        end_pin(Reason::Closed, &RecordedPinWindow::new(0x4100));
        assert!(
            !super::super::requests::pinned(),
            "the window came down when it was closed"
        );
        assert!(
            !crate::app::seam::the_pin_is_up(),
            "and published no pin of the tray's on its way out"
        );
    }

    /// Ending a detached pin clears the tray's `PIN_UP` and resets the document mode to the
    /// setting's. A window of its own never writes the tray copy `true`, but a stale `true` reads
    /// as a pin up to cold-press gates (every press dropped); `end_pin` writes `false`
    /// unconditionally and `forget_the_pins_document_mode` restores the setting's mode.
    #[test]
    fn ending_a_detached_pin_clears_the_tray_copy_and_the_document_mode() {
        let _room = the_room_to_itself();

        install(PinnedPreview::for_test());
        detach_the_pinned_window();
        let _flipped = AWindowOfItsOwnNoLonger;

        // Tray copy left `true` in this process's block, as a road that wrote it before the flip
        // (or to another block than the detach cleared) would leave it.
        PIN_UP.store(true, Ordering::Release);
        assert!(
            crate::app::seam::the_pin_is_up(),
            "the tray copy stands before the end, whatever the window is"
        );
        let setting = crate::config::snapshot().pdf_full_mode;
        super::super::pin_lifecycle::set_the_pins_document_full(!setting);

        end_pin(Reason::Closed, &RecordedPinWindow::new(0x4100));

        assert!(
            !crate::app::seam::the_pin_is_up(),
            "and the end clears it, detached or not: no pin stands for it to name"
        );
        assert_eq!(
            super::super::pin_lifecycle::the_pinned_document_is_full(),
            setting,
            "and the pin's document mode is the setting's again, where no pin stands"
        );
    }

    /// A detached window follows no listing, and the detach publishes
    /// `PIN_FOLLOWS_THE_LISTING` false itself rather than waiting for the tick's publish
    /// (`src/ui/preview_window/event_loop.rs`), so no press in Explorer between detach and next
    /// tick reads old `true` and suppresses the lowering.
    #[test]
    fn detaching_clears_the_pin_follows_the_listing_fact() {
        let _room = the_room_to_itself();
        let follows_before = crate::app::seam::the_pin_follows_the_listing();

        let mut pin = PinnedPreview::for_test();
        pin.path = PathBuf::from("sound.flac");
        install(pin);
        crate::app::seam::publish_the_pin_follows_the_listing(true);

        let _flipped = AWindowOfItsOwnNoLonger;
        detach_the_pinned_window();

        assert!(
            !crate::app::seam::the_pin_follows_the_listing(),
            "a detached window follows no listing, from the detach itself"
        );

        end_pin(Reason::Closed, &RecordedPinWindow::new(0x4100));
        crate::app::seam::publish_the_pin_follows_the_listing(follows_before);
    }

    /// A detached window keeps the `Always on Top` answer it inherited: detach snapshots it with
    /// `remember_the_detached_windows_always_on_top` before the flip, and
    /// `src/ui/preview_window/pin_lifecycle.rs::pin_always_on_top_for` returns it while
    /// `pin_always_on_top_affect_detached_window` (`Shared Across Windows`) is off, until the
    /// window's own button moves it.
    #[test]
    fn detaching_remembers_the_always_on_top_answer_it_inherited() {
        let _room = the_room_to_itself();
        let before = {
            let config = crate::config::snapshot();
            (
                config.pin_always_on_top,
                config.pin_always_on_top_affect_detached_window,
            )
        };

        for inherited in [false, true] {
            {
                let mut config = crate::CONFIG.lock().unwrap_or_else(|e| e.into_inner());
                config.pin_always_on_top = inherited;
                config.pin_always_on_top_affect_detached_window = false;
            }

            install(PinnedPreview::for_test());
            let _flipped = AWindowOfItsOwnNoLonger;
            detach_the_pinned_window();

            assert_eq!(
                crate::app::detach::detached_always_on_top(),
                Some(inherited),
                "the answer in force at the detach is the one the window keeps"
            );
            assert_eq!(
                super::super::pin_lifecycle::pin_always_on_top(),
                inherited,
                "and the detached window reads that answer back"
            );
            end_pin(Reason::Closed, &RecordedPinWindow::new(0x4100));
        }

        {
            let mut config = crate::CONFIG.lock().unwrap_or_else(|e| e.into_inner());
            config.pin_always_on_top = before.0;
            config.pin_always_on_top_affect_detached_window = before.1;
        }
    }

    /// A detached window is not a hover viewer, so the hover frame cache is emptied. The frame on
    /// screen survives through the media's own `Arc`; what goes is every frame the hover sweep
    /// left in `IMAGE_CACHE` (budget `CONFIG.image_cache_mb`, default 128 MB; see
    /// `src/ui/preview_window/image_cache.rs`).
    #[test]
    fn detaching_gives_the_hover_frame_cache_back() {
        let _room = the_room_to_itself();

        crate::ui::preview_window::clear_image_cache();
        let key = super::super::ImageCacheKey {
            path: PathBuf::from("hovered-elsewhere.png"),
            version: super::super::FileVersion {
                modified: None,
                len: 0,
            },
            width: 4,
            height: 3,
            metadata: 0,
        };
        let frame =
            std::sync::Arc::new(super::super::ImageFrame::new(vec![1u8; 4 * 3 * 4], 4, 3, 0));
        super::super::image_cache_put(key, std::sync::Arc::clone(&frame));
        assert_eq!(
            super::super::IMAGE_CACHE.lock().unwrap().entries.len(),
            1,
            "a hovered frame is in the cache before the detach"
        );

        install(PinnedPreview::for_test());
        let _flipped = AWindowOfItsOwnNoLonger;
        detach_the_pinned_window();

        assert_eq!(
            super::super::IMAGE_CACHE.lock().unwrap().entries.len(),
            0,
            "the hover cache belongs to the viewer this process was and goes with the detach"
        );
        assert_eq!(
            std::sync::Arc::strong_count(&frame),
            1,
            "and a frame the window itself is holding is left alive by the media's own reference"
        );

        end_pin(Reason::Closed, &RecordedPinWindow::new(0x4100));
    }

    fn row_at(rows: &[crate::text::pin_chrome::MenuRow], label: &str) -> usize {
        rows.iter()
            .position(|row| row.label == label)
            .unwrap_or_else(|| panic!("the menu holds the {label} row"))
    }
}
