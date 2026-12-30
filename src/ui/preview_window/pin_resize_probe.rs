//! Temporary resize-step diagnostic, gated by presence of `RHP_RESIZE_TRACE` in the environment:
//! one line per resize step to the pin trace file (`pin_trace::write`).
//!
//! The line carries the requested box, whether the step grew or shrank, and the two costs of the
//! surviving film road: chrome paint (`Step::paint`) and film host placement (`Step::host`). The old
//! child-fit/uncovered-strip fields went with the child road; nothing of the player is asked for a
//! box across a step now.
//!
//! Not a setting. The variable is presence-only and read once (`ASKED`); unset means no line is
//! built and only one thread-local borrow per measured call site (`a_step_started`). To remove:
//! delete this module and its `mod` line, the calls to `begin_step`, `end_step`, `a_step_started`,
//! `note_the_paint`, `note_the_host_placement`, and the test seam in
//! `src/ui/preview_window/tests/pin_resize.rs` — the compiler names every one.

#[cfg(test)]
use std::cell::Cell;
use std::fmt::Write as _;

use super::*;

/// Environment variable requesting one trace line per resize step.
const RESIZE_TRACE_VARIABLE: &str = "RHP_RESIZE_TRACE";

/// Whether the trace was requested, read once: a fact about the run, not a pin, so a variable set
/// after startup changes nothing and two runs stay comparable.
static ASKED: Lazy<bool> = Lazy::new(|| std::env::var_os(RESIZE_TRACE_VARIABLE).is_some());

#[cfg(test)]
thread_local! {
    /// Test override for the machine's answer (`stand_the_trace_in`).
    static STAND_IN: Cell<Option<bool>> = const { Cell::new(None) };
}

/// Override the trace gate on this thread for tests (`None` restores the machine's answer); per
/// thread because tests run concurrently.
#[cfg(test)]
pub(super) fn stand_the_trace_in(answer: Option<bool>) {
    STAND_IN.with(|held| held.set(answer));
}

/// Whether the trace is enabled (`ASKED`), unless a test overrode it on this thread.
fn asked() -> bool {
    #[cfg(test)]
    if let Some(answer) = STAND_IN.with(|held| held.get()) {
        return answer;
    }
    *ASKED
}

/// One resize step as measured: requested box, direction, and the two costs of the film road.
pub(super) struct Step {
    pub(super) box_: ScreenRegion,
    pub(super) grew: bool,
    /// Chrome paint span: `src/ui/preview_window/paint.rs::render_pinned_preview_at` through its
    /// `UpdateLayeredWindow` and `pin_chrome_strips::sync_the_chrome_strips` (`note_the_paint`).
    pub(super) paint: Option<Duration>,
    /// Film host placement span in `src/ui/preview_window/pin_film_host.rs::place_the_pin_film_host`:
    /// `SetWindowPos` (when the rect changed) plus `pin_film_thumbnail::the_band_was_placed`;
    /// excludes `place_the_chrome_strips`.
    pub(super) host: Option<Duration>,
}

thread_local! {
    /// Step being measured on this thread while a resize step is in flight and the trace is on.
    static STEP: RefCell<Option<Step>> = const { RefCell::new(None) };
}

/// Freshly opened step: box and direction known, every cost still unmeasured.
pub(super) fn a_step_at(box_: ScreenRegion, grew: bool) -> Step {
    Step {
        box_,
        grew,
        paint: None,
        host: None,
    }
}

/// Begin measuring a resize step at the requested box and direction; stores nothing when
/// `RHP_RESIZE_TRACE` is unset.
pub(super) fn begin_step(box_: ScreenRegion, grew: bool) {
    if !asked() {
        return;
    }
    STEP.with(|step| *step.borrow_mut() = Some(a_step_at(box_, grew)));
}

/// Close the step: write one line with the costs it paid to the pin trace file (`pin_trace::write`);
/// no-op if no step is open.
pub(super) fn end_step() {
    let Some(step) = STEP.with(|step| step.borrow_mut().take()) else {
        return;
    };
    pin_trace::write(&a_step_line(&step));
}

/// Start instant for a measurement inside a step, or `None` when no step is open: asked before
/// paying for an `Instant` in `render_pinned_preview_at` and `place_the_pin_film_host`.
pub(super) fn a_step_started() -> Option<Instant> {
    STEP.with(|step| step.borrow().as_ref().map(|_| Instant::now()))
}

/// Record chrome paint duration when a step is open.
pub(super) fn note_the_paint(started: Option<Instant>) {
    if let Some(started) = started {
        note_in_the_step(|step| step.paint = Some(started.elapsed()));
    }
}

/// Record film host placement duration when a step is open.
pub(super) fn note_the_host_placement(started: Option<Instant>) {
    if let Some(started) = started {
        note_in_the_step(|step| step.host = Some(started.elapsed()));
    }
}

/// Run `note` on the open step, if any.
fn note_in_the_step(note: impl FnOnce(&mut Step)) {
    STEP.with(|step| {
        if let Some(step) = step.borrow_mut().as_mut() {
            note(step);
        }
    });
}

/// Format one step line (`pin_trace::write`): `resize step box {left},{top},{W}x{H} {grew|shrank}
/// paint {cost} host {cost}`.
pub(super) fn a_step_line(step: &Step) -> String {
    let (left, top, right, bottom) = step.box_;
    let mut line = String::with_capacity(96);
    let _ = write!(
        line,
        "resize step box {left},{top},{}x{} {} paint ",
        right - left,
        bottom - top,
        if step.grew { "grew" } else { "shrank" },
    );
    write_a_cost(&mut line, step.paint);
    line.push_str(" host ");
    write_a_cost(&mut line, step.host);
    line
}

/// Format one cost as `{:.3}ms`, or `-` when the step did not measure it.
fn write_a_cost(line: &mut String, took: Option<Duration>) {
    match took {
        Some(took) => {
            let _ = write!(line, "{:.3}ms", took.as_secs_f64() * 1000.0);
        }
        None => line.push('-'),
    }
}

/// Clear the current thread's open step so a reused test thread does not keep measuring one.
#[cfg(test)]
pub(super) fn forget_the_step() {
    STEP.with(|step| *step.borrow_mut() = None);
}
