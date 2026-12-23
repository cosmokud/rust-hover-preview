//! The pin's road out of being a pin: the caption's **Detach Window** button, the same row in both
//! menus, and the sound card's own button. Every one of them funnels into
//! [`detach_the_pinned_window`].
//!
//! **Nothing is reopened.** The file is already open here, the player that plays it is already begun,
//! and a sound is already at its own second — so detaching reads no file, starts no player and seeks
//! nothing. The pin becomes a window of this process's own, the tray is told that the viewer which
//! serves the hovers has left, and the process the tray began begins another (see `crate::app::detach`
//! and `app::viewer`). The notifications here are two published facts and one seam message, which is
//! why this is answered on whatever thread pressed the button.
//!
//! **What the hovers left in memory stays behind with the hover viewer.** This process is now a
//! window of its own: it serves no hovers, so the decoded frames of every file hovered before the
//! detach are dead weight — and a detached window is never empty, so neither the idle surface
//! release nor the away flush ever runs in it (see `nothing_is_on_screen_here`). The frame on
//! screen is held by the media's own `Arc` and is not taken by the clear; only the cache's
//! references and the other hover caches are given back (see `clear_image_cache`).
//!
//! What is left of the old road — the hand-off, the box, the second a sound had got to — is kept for the
//! `--detach` process to be deleted with (see `crate::app::detach`).

use std::sync::atomic::Ordering;

use super::pin_window::{pin_state, PIN_UP};

/// Detach the pinned window: it stops being a pin of the tray's and becomes a window of its own, here,
/// showing the picture it was showing while the caches the hover viewer had filled are given back.
///
/// Does nothing where there is no pin to detach — every road that reaches here after the pin it was drawn
/// for has gone — nothing where this window is one of its own already, and nothing where the run has no
/// block for the viewer the detach would leave it owing.
pub(super) fn detach_the_pinned_window() {
    // A window of its own has nothing left to become: it *is* the window a pin is detached to be, and
    // every road that offers the button — the caption's mark, a sound card's own button and both menus —
    // draws itself saying so. This is the one place that is true whatever is drawn.
    if crate::app::detach::is_detached() || !a_pin_is_standing() {
        return;
    }

    // **A window of its own is one the run has to be able to draw in.** The viewer that becomes it keeps the
    // block it claimed, and the tray begins another to serve the hovers it leaves, so a run with no block
    // left for that one would leave a window standing and the hovers with nobody — every hover after it put
    // in a ring nothing reads. Refused here, before the flip: the pin stays a pin and the hovers keep working
    // (see `seam::SEAM_VIEWERS` and `seam::a_block_can_be_had`).
    if !crate::app::seam::a_block_can_be_had() {
        // shortcut: a block claimed between this question and the tray's spawn still costs the replacement,
        // which the next hover begins again once a block is had; upgrade to one reserved for it.
        if std::env::var_os("RHP_SEAM_TRACE").is_some() {
            eprintln!("seam: no block for the window this pin would become; it stays a pin");
        }

        return;
    }

    // **The notice goes first, because the rings are the road only until the flip below.** It is what
    // begins the viewer that draws the hovers from here on, and this process stops reading that ring the
    // moment it is a window of its own (see `app::seam::the_preview_ring_is_ours`).
    crate::app::seam::send_tray(crate::app::seam::TrayMessage::ViewerDetached(
        std::process::id(),
    ));

    // The tray's half: the file is no longer what a click in the listing would be sent to, and no pin is up —
    // so a hover is admitted again over a window that keeps standing. Written through the published copies
    // and not through `pin_window::publish_pin_up`, because this process's own copy is the window this call
    // keeps (see `pin_window::PIN_UP_HERE`).
    crate::app::seam::publish_the_pinned_path(None);
    PIN_UP.store(false, Ordering::Release);
    // And no press in the listing is a pick this window follows: the fact goes down with the pin, before
    // the flip below gives a press a tick to read the old one (see `app::seam::PIN_FOLLOWS_THE_LISTING`).
    crate::app::seam::publish_the_pin_follows_the_listing(false);

    // And the window's own, last: nothing is taken up, nothing is read, no box is rebuilt, and every press
    // the chrome draws from here on reads the window as one of its own (see
    // `crate::app::detach::this_window_is_its_own`). What it stays always on top with is the answer it
    // was detached with, remembered before the flip so the window keeps the band it had.
    let inherited = super::pin_lifecycle::pin_always_on_top();
    crate::app::detach::remember_the_detached_windows_always_on_top(inherited);
    // And the levels it plays at: the standing pin's own level for its kind, and the setting's (or
    // the pin's kept level) for the other, so the window has a volume of its own from here on and
    // neither reads nor writes the shared one (see `app::detach::detached_volume`).
    let standing = pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.volume));
    let video = super::pin_chrome_layout::pin_level_for(standing, false);
    let audio = super::pin_chrome_layout::pin_level_for(standing, true);
    crate::app::detach::remember_the_detached_windows_volume(video, audio);
    crate::app::detach::this_window_is_its_own();

    // The hover caches belong to the viewer this process was; the detached window is not a viewer any
    // more. The picture on screen is the media's own reference, so nothing it is showing is taken.
    crate::ui::preview_window::clear_image_cache();
    crate::others_cache::flush();
}

/// Whether there is a pin on this screen to detach: the state rather than either published copy, because
/// the copies answer the chrome's question and this one is the road's own.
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

    /// The flip is a process's own for the rest of its life, and a test process outlives more windows than
    /// one: the flag is turned back off when this goes out of scope, including when a body panics.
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

        // **The notice the tray begins another viewer from**, and it names this process: that is the one
        // which is standing on the screen from here on and serving no hovers.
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

        // **The pin stops being a pin, and the window keeps standing.** No pin of the tray's is up — so a
        // hover is admitted again over this window — and no file is named where a click would be sent, while
        // this process still has a window to draw and still has the file in it.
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

        // **And every road out is drawn as spent**, from the same flag: the caption's mark, the rows of both
        // menus, and the button in a sound card's own top margin.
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

        // The window's own end goes on working in a window of its own, and ends nothing else.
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

    /// **Ending a window of its own's pin clears the tray's copy and the pin's document
    /// mode, detached or not.** A window of its own never writes the tray copy `true` (see
    /// the test above) — but a `true` standing in the block this process serves, by whatever
    /// road it got there, is a pin the cold press's gates read as up while no pin stands,
    /// and every press after it would be dropped. The end writes `false` unconditionally;
    /// standing detached before the end changes nothing about it. The document mode goes
    /// back to the setting's with the pin, where no pin stands to have one of its own.
    #[test]
    fn ending_a_detached_pin_clears_the_tray_copy_and_the_document_mode() {
        let _room = the_room_to_itself();

        install(PinnedPreview::for_test());
        detach_the_pinned_window();
        let _flipped = AWindowOfItsOwnNoLonger;

        // The tray copy standing in this process's block, as a road that wrote it before
        // the flip (or to another block than the detach cleared) would leave it.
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

    /// **A window of its own follows no listing, and the press road is told so from the detach itself.**
    /// The preview loop publishes the fact down on every tick a detached window draws (see `event_loop`),
    /// and the detach writes it down here too, so there is no tick between the detach and a press in
    /// File Explorer in which the press road reads the old fact and suppresses the lowering.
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

    /// **A detached window keeps the `Always on Top` answer it inherited.** Detaching snapshots
    /// the setting before the flip, so the first tick and every reload after keep the window in
    /// the band it had until `Shared Across Windows` reaches it or its own button moves it.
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

    /// **A detached window is not a hover viewer, so the frames the hovers cached are given back.**
    /// The picture on screen is the media's own reference, which the clear does not touch; what goes
    /// is every other frame the hover sweep left in `IMAGE_CACHE` (up to 128 MB of them).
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
