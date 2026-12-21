//! Detached viewer exit latch: ends a detached viewer process once its pin closes.

use std::sync::atomic::{AtomicBool, Ordering};

use super::requests::pinned;
use crate::app::detach;

/// Latches true once a detached viewer's pin has been observed up, so closing it exits the process.
static THIS_WINDOW_WAS_UP: AtomicBool = AtomicBool::new(false);

/// Whether a detached viewer process may end now: it has been a window of its own with its pin up,
/// the pin is down, and no repin is owed it.
///
/// **A repin takes the pin down without ending the window.** Switching a document pin's mode ends
/// its pin for a moment and takes its file up again through a hover (see
/// `pin_bubble::switch_document_mode` and the preview loop's repin ask), and a detached window is
/// the same pin in a process of its own: the process has to stay alive while the synthetic hover
/// settles and the pin is promoted back. Without this gate the end of the pin for the switch was
/// the end of the process that drew the window.
fn a_detached_window_may_go(
    detached: bool,
    pinned: bool,
    was_up: bool,
    a_repin_is_owed: bool,
) -> bool {
    detached && !pinned && was_up && !a_repin_is_owed
}

/// End a detached viewer process once its standalone pin closes, or keep it alive while
/// `a_repin_is_owed` says the pin is coming back through the hover its mode switch raised.
pub(super) fn settle(a_repin_is_owed: bool) {
    let detached = detach::is_detached();
    let up = pinned();

    if detached {
        if up {
            THIS_WINDOW_WAS_UP.store(true, Ordering::Release);
        } else if a_detached_window_may_go(
            detached,
            up,
            THIS_WINDOW_WAS_UP.load(Ordering::Acquire),
            a_repin_is_owed,
        ) {
            detach::the_process_may_go();
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_detached_window_spends_a_repin_before_the_process_goes() {
        assert!(
            !a_detached_window_may_go(true, false, true, true),
            "a detached window whose pin is down for a repin keeps its process"
        );
        assert!(
            a_detached_window_may_go(true, false, true, false),
            "and goes once the pin has closed with no repin owed"
        );
        assert!(
            !a_detached_window_may_go(true, true, true, false),
            "a pin still standing keeps the process alive"
        );
        assert!(
            !a_detached_window_may_go(true, false, false, false),
            "a pin that was never up ends nothing"
        );
        assert!(
            !a_detached_window_may_go(false, false, true, false),
            "an ordinary viewer never ends through this latch"
        );
    }
}
