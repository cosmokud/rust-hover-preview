//! Detached viewer exit latch: ends a detached viewer process once its standalone pin closes,
//! unless a repin is owed for a document-mode switch.

use std::sync::atomic::{AtomicBool, Ordering};

use super::requests::pinned;
use crate::app::detach;

/// Latches true once `settle` observes a detached pin up (never cleared in production); a pin never
/// seen up cannot end the process.
static THIS_WINDOW_WAS_UP: AtomicBool = AtomicBool::new(false);

/// CONTRACT: true iff `detached && !pinned && was_up && !a_repin_is_owed` — a detached process whose
/// pin was up, is now down, and has no repin owed.
///
/// WHY `a_repin_is_owed`: switching a document pin's mode ends the pin briefly and re-takes its file
/// through a synthetic hover, then promotes it back (`pin_bubble::switch_document_mode` ->
/// `crate::app::seam::ask_for_a_repin`, consumed by the preview loop's `repin_owed`). A detached
/// window is the same pin in its own process, so the pin-down moment must not exit it while the
/// synthetic hover settles and the pin is promoted back; without this gate the switch killed the
/// process that drew the window.
fn a_detached_window_may_go(
    detached: bool,
    pinned: bool,
    was_up: bool,
    a_repin_is_owed: bool,
) -> bool {
    detached && !pinned && was_up && !a_repin_is_owed
}

/// Tick hook (called each preview-loop tick): latch the pin ever up; when detached, pin down, latch
/// set and no repin owed, end the process (`crate::app::detach::the_process_may_go`). Non-detached
/// processes are a no-op.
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
