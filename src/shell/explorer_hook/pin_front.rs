//! Foreground-change reading for a pinned tick (`PinFront`): reports when the Explorer-foreground
//! value flips while a pin is up, which is when the item and view caches are dropped.
//!
//! WHY a transition is not a demotion: a press inside the already-active frame moves no
//! foreground (the frame stays foreground; only a child's focus moves), so lowering the pin on
//! "Explorer came to the front" waited for a transition a press cannot make. The press road lowers
//! the pin behind the window a press landed in itself
//! (`src/shell/explorer_hook/window_state.rs::a_press_puts_us_behind`).
//!
//! What is left is the cache drop: the caches a pick is answered from are frozen while a pin is
//! up, and the pin taking the focus or giving it back is exactly when the user is about to pick,
//! so the caches are dropped on the transition's tick
//! (`src/shell/explorer_hook/main_loop.rs` calls `forget_item` + `forget_window_views` on
//! `FrontReading::changed`).
//!
//! INVARIANT: nothing reads the foreground while no pin is up;
//! `src/shell/explorer_hook/main_loop.rs` calls `pin_is_down` on every unpinned tick, so the next
//! pin's first reading is its baseline rather than a stale transition from the pin before.

/// Pin foreground baseline: `up` is true once a pinned tick has been read and false after
/// `pin_is_down`; `explorer_foreground` is the last pinned reading's `is_foreground_explorer`
/// value (the foreground is a listing this hook answers for; see
/// `src/shell/explorer_hook/window_state.rs::is_foreground_explorer`).
#[derive(Default)]
pub(super) struct PinFront {
    up: bool,
    explorer_foreground: bool,
}

/// One pinned tick's foreground reading (see `PinFront::read`).
#[derive(Clone, Copy, Default)]
pub(super) struct FrontReading {
    /// True only when a prior pinned reading exists and `explorer_foreground` differs from it:
    /// what the item and view caches are dropped on, since the pin taking the focus or giving it
    /// back is when the user is about to pick while the caches are frozen.
    pub(super) changed: bool,
}

impl PinFront {
    /// Mark no pin as up; the next `read` is treated as a new pin's baseline (`changed == false`).
    pub(super) fn pin_is_down(&mut self) {
        self.up = false;
    }

    /// Read `explorer_foreground` on a pinned tick and report whether it changed from the last
    /// pinned reading.
    ///
    /// CONTRACT: the first `read` after default construction or `pin_is_down` sets `up` and
    /// returns `changed == false`; later reads return `changed == (explorer_foreground != last)`.
    pub(super) fn read(&mut self, explorer_foreground: bool) -> FrontReading {
        let changed = self.up && explorer_foreground != self.explorer_foreground;

        self.up = true;
        self.explorer_foreground = explorer_foreground;

        FrontReading { changed }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A pin's first pinned reading is its baseline: Explorer stays foreground across a listing
    /// press (the pin window is `WS_EX_NOACTIVATE`), so every `read(true)` reports no change.
    #[test]
    fn a_pin_raised_over_a_listing_reads_its_baseline() {
        let mut front = PinFront::default();

        let raised = front.read(true);
        assert!(!raised.changed, "a pin's first reading is its baseline");

        for _ in 0..5 {
            assert!(!front.read(true).changed, "and a press in it moves it not");
        }
    }

    /// A foreground flip while a pin is up reports `changed == true` in both directions: the pin
    /// taking the focus (`true -> false`) and the listing taking it back (`false -> true`).
    #[test]
    fn the_pin_taking_the_focus_and_giving_it_back_is_the_drop() {
        let mut front = PinFront::default();
        front.read(true);

        let pin_held_it = front.read(false);
        assert!(
            pin_held_it.changed,
            "the caches go with the pin taking the focus"
        );

        let listing = front.read(true);
        assert!(listing.changed, "and with the listing taking it back");
    }

    /// `pin_is_down` clears the baseline: the next `read` reports `changed == false` regardless of
    /// the previous pin's last reading.
    #[test]
    fn the_baseline_belongs_to_the_pin_that_is_up() {
        let mut front = PinFront::default();
        front.read(true);
        front.read(false);

        front.pin_is_down();
        let raised = front.read(true);
        assert!(
            !raised.changed,
            "a pin that has just come up is asked its baseline, not the pin before's"
        );
    }
}
