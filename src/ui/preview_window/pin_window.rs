//! The pin's lifecycle: `PinState`/`PinUp` under one lock, the published lock-free facts, and the
//! `PinWindow` seam (`src/ui/preview_window/pin_window/window.rs`) each exit road acts on.
//!
//! INVARIANT: one teardown list (`end_pin`) reached from both ends. Everything a pin holds (the
//! window, its walk, its keyboard claim, its command queue) lives in `PinState::Up` under
//! `PIN_STATE`; `PinState::Ending` has no field to hold any of it, so a pin the watchdog kills
//! cannot keep a keyboard claim, a queued walk or a command meant for whatever pin comes next.
//!
//! Two ends (`Reason::exit` -> `PinExit`): `PinExit::Loop` is the preview loop's own tick, which
//! owns the windows and is turning, so it calls them directly; `PinExit::Watchdog` is
//! `Reason::Hung`, a thread that gave up on the loop and must not wait on it or make it answer —
//! capture release is posted (`WM_PIN_RELEASE_POINTER`), the bubble hide runs on a spawned thread
//! and the window hide is returned as `PinHide::OnItsOwnThread`.
//!
//! Deliberately NOT in here: pin geometry and press handling (`pin_geometry.rs`, `pin_input.rs`);
//! the planner's in-flight walk, whose lock is held across a `Condvar::wait_timeout` (folding it
//! in would put `PIN_STATE` on a wait path); the loop liveness clock, an atomic because the
//! watchdog reads it from a thread that must not block on the loop's lock (`src/ui/preview_window/tick.rs::note_pin_alive`);
//! and what the Explorer hook asks each tick (`PIN_UP`, `PIN_RESUMED`, `PIN_HANDED_OFF`), published
//! in `crate::app::seam` because a hook blocked behind a stopped preview thread stops answering
//! Explorer.
//!
//! `PinWindow` is the whole window seam: teardown/focus/post calls plus the drag's `pointer`,
//! `window_box`, `capture`, `release_capture` and `repaint` — both halves of the capture handoff
//! on one trait so they cannot disagree (`pin_drag.rs::begin_pin_drag`). No `move`/`blit`: nothing
//! on an exit road moves or paints the preview window (the pin's box is chosen at take-up,
//! `pin_install.rs::take_up_pinned_window_with_facts`, or on restore `pin_bubble.rs::placed_pin_box`),
//! and the rest of a drag (`pin_geometry.rs::apply_pin_drag`: `SetWindowPos` plus a resize repaint
//! whose `UpdateLayeredWindow` carries a frame's pixels) would need a seam wide enough to carry a
//! paint — the box a drag delta yields is arithmetic on four numbers
//! (`pin_geometry.rs::resize_pinned_window`). Nothing of the player either: a drag moves this
//! app's window and one rectangle, while a film is a `DwmRegisterThumbnail` of a source window no
//! gesture moves (`pin_film_thumbnail.rs`).

use std::collections::VecDeque;
use std::sync::atomic::{AtomicBool, AtomicU64, Ordering};
use std::sync::{Mutex, MutexGuard};

use windows::Win32::Foundation::HWND;

use super::pin_trace::note_pin_trace;
use super::{pin_lifecycle, subtitle_files, PinCommand, PinStep, PinnedPreview, ScreenRegion};

mod window;

pub(super) use window::PinWindow;
#[cfg(test)]
pub(super) use window::{PinWindowCall, RecordedPinWindow};

/// `WM_APP + 4`: posted to the pin's window so the loop thread releases its pointer capture; only
/// the watchdog road posts it (`end_pin`, `PinExit::Watchdog`).
///
/// GOTCHA: posted, never sent — the watchdog must not wait on the loop it gave up on; the handler
/// (`src/ui/preview_window/window_proc.rs`) calls `release_pin_capture` when the loop comes back,
/// because a window that returns still holding capture leaves a desktop nothing can be clicked on
/// (see `src/ui/preview_window/tick.rs::spawn_pin_watchdog`).
pub(super) const WM_PIN_RELEASE_POINTER: u32 = windows::Win32::UI::WindowsAndMessaging::WM_APP + 4;

/// Which of the two ends is taking a pin down, and therefore what it may ask of the window.
///
/// Derived from `Reason::exit`, never chosen by a caller: the window work used to be written out
/// once per hand, and the copies drifted.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinExit {
    /// Preview loop's own tick: owns the windows and is turning. The ordinary hover take-down
    /// hides the pin windows (`PinHide::WithTheTakeDown`); this end releases capture and hides the
    /// bubble on the loop thread.
    Loop,
    /// Watchdog's thread, which gave up on the loop: asks by posted message, hides the bubble on a
    /// spawned thread and returns `PinHide::OnItsOwnThread`.
    Watchdog,
}

impl PinExit {
    /// Whether this end may call `ReleaseCapture` itself.
    ///
    /// CONTRACT: true only for `PinExit::Loop`. Capture is per-thread and the loop thread took it
    /// (`SetCapture`); the watchdog thread holds none, so it must not try — it posts
    /// `WM_PIN_RELEASE_POINTER` for a loop that comes back instead.
    fn may_release_pointer(self) -> bool {
        self == PinExit::Loop
    }
}

/// Why a pin is being taken down; derives the exit road (`Reason::exit`).
///
/// Callers name a reason instead of choosing a road: every reason but `Reason::Hung` is the
/// loop's own tick, and only the watchdog passes `Hung`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum Reason {
    /// Pin's own close: caption cross (`PinCommand::Close`), a close sent to a detached window
    /// (`src/ui/preview_window/window_proc.rs::close_asked_of_the_window`), the pin key's second
    /// press, or `Esc`. Answered by the loop, which owns the window, player and page.
    Closed,
    /// Asked from outside the loop: previews turned off, trigger key holding them back, pin gate
    /// closed, a repin ask, a hand-over road, or the machine resumed from sleep. The request is not
    /// the take-down; the loop ends the pin on its next tick (`crate::app::seam::PIN_END_REQUESTED`
    /// -> `end_pin_state`).
    Asked,
    /// The kind behind the pin, or the pin's own gate, was switched off.
    SwitchedOff,
    /// What the pin is a window onto came apart: the player process is gone, or the engine took a
    /// document and never drew it.
    MediaGone,
    /// The loop stopped turning while a pin was up and the watchdog thread ended it; the only
    /// reason whose road is not the loop's own.
    Hung,
}

impl Reason {
    /// Which end takes this pin down.
    ///
    /// INVARIANT: `Hung` -> `PinExit::Watchdog`, every other reason -> `PinExit::Loop`; derived so
    /// no caller can put the watchdog's road on a close or the loop's road on a kill.
    pub(super) fn exit(self) -> PinExit {
        match self {
            Reason::Hung => PinExit::Watchdog,
            _ => PinExit::Loop,
        }
    }
}

/// Everything a pin holds while it is up (the `PinState::Up` payload).
///
/// Gathers what used to be separate globals that could outlive their pin: the pin itself
/// (`pin_model.rs::pin_is_collapsed` reads `Up(pin).collapsed`), a keyboard claim (the watchdog's
/// stranded caret), a command queue answered into whatever pin came next, and a walk answering a
/// press on a gone window. `PinState::end` moves the whole `PinUp` out into `Ending(reason)`,
/// which has no field for any of them.
pub(super) struct PinUp {
    /// The pin window and everything shown in it (geometry, chrome, pointer/player facts).
    pin: PinnedPreview,
    /// The walk the pin is standing on and the playlist `PinStep` steps through.
    ///
    /// WHY a field of the pin, not a loop local: a walk is the pin's session — a press, a film end
    /// of file and a sound's end of file all step the same walk
    /// (`audio_engine.rs::wrap_audio_player`, `pin_walk.rs::ask_pin_walk`) — and `PinState::end`
    /// drops it with the pin, so the next pin starts on the file the user names. Dropping it while
    /// the pin stands would restart the playlist on every file end and leave **Previous** nowhere
    /// to go back to.
    ///
    /// NOT here: the planner's in-flight walk, whose lock is held across a wait (see the module
    /// note). This is the answered walk standing on the file on screen.
    walk: Option<PinStep>,
    /// The keyboard claim this pin holds, or `None` while it holds none.
    ///
    /// WHY one `Option<PinKeyboard>`: it replaces two independent globals (one "taken", one
    /// "previous foreground") that could disagree; ending needs both or neither, so a claim with
    /// no `behind` has no spelling here.
    keyboard: Option<PinKeyboard>,
    /// Commands the chrome left for the loop, oldest at the front.
    ///
    /// WHY a `VecDeque` and not a slot: a double-click on `Next` delivers two `WM_LBUTTONUP`s
    /// inside the system double-click time, and a slot dropped the first — one file walked where
    /// two were asked for. Bound and drop policy: see `PIN_COMMANDS_MAX` and `ask_pin`.
    /// WHY on the pin: `PinState::end` clears the queue in the same move that takes the window, so
    /// a `Close` left by one pin cannot fire at the next pin's chrome.
    commands: VecDeque<PinCommand>,
}

/// Bound of `PinUp::commands`; at 15 ms per tick (`DEFAULT_TICK_MS`) a full queue means the loop
/// is behind, not the hand ahead. `ask_pin` drops the oldest (front) when full so the latest
/// intent survives.
const PIN_COMMANDS_MAX: usize = 16;

/// The keyboard a pin has taken, and the window to put it back to.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
struct PinKeyboard {
    /// Foreground window recorded when the keyboard was taken (`GetForegroundWindow` in
    /// `pin_model.rs::pin_take_focus` / `pin_take_the_caret`), or `0` when none was in front.
    ///
    /// UNIT: raw `HWND` as `isize`; `0` == `HWND(0)`. `hand_keyboard_back` treats `0` as no
    /// recorded destination (skips `the_window_behind` and hands nothing back).
    behind: isize,
}

/// Which of the three places a pin is in.
///
/// `Down` and `Ending` both mean no pin is up; `Ending` remembers the `Reason` of the last end
/// (read by tests) while holding nothing, so a state that is over cannot still own a pin.
///
/// WHY not box `PinUp`: the value lives behind one `Mutex` static and is read under that lock;
/// boxing would add an allocation and a pointer chase to every read for no win (the largest
/// variant is stored once, not per read).
#[allow(clippy::large_enum_variant)]
pub(super) enum PinState {
    /// No pin up, and no end remembered since the last take-up.
    Down,
    /// A pin is up and holds `PinUp`.
    Up(PinUp),
    /// A pin is over; records the end that took it. Holds nothing.
    Ending(#[cfg_attr(not(test), allow(dead_code))] Reason),
}

/// The pin's lifecycle under one lock: the only owner of `PinState`.
///
/// INVARIANT: never hold a `PIN_STATE` guard across a window call — the window procedure re-enters
/// this thread (`WM_CAPTURECHANGED` -> `pin_capture_lost` -> `pin_state()`, `WM_ACTIVATE` ->
/// `pin_release_focus` -> `release_keyboard()`) and the mutex is not reentrant (`end_pin`).
/// WHY one mutex: the pin used to be four globals plus a window style, written and cleared from
/// three drifting hand-written lists; a watchdog kill then left the keyboard claim and foreground
/// behind because nothing tied them to a pin that existed.
static PIN_STATE: Mutex<PinState> = Mutex::new(PinState::Down);

/// The pin's state, or `None` when the lock is poisoned.
///
/// CONTRACT: every reader reads a poisoned lock as "no pin"; `end_pin` is the one place that reads
/// through poison (`into_inner`) so a pin left up by an unwinding thread can still be taken down.
pub(super) fn pin_state() -> Option<MutexGuard<'static, PinState>> {
    PIN_STATE.lock().ok()
}

/// Non-blocking `pin_state`: `None` when the lock is held or poisoned.
///
/// Callers may not block: the wheel-hook region queries (`pin_model.rs::pin_zoom_keep_alive_try`,
/// `pin_model.rs::the_models_band`, `pin_playlist.rs::pin_playlist_keep_alive_try`) and the film
/// host's drag check (`pin_film_host.rs::a_resize_drag_is_live`). A hook procedure that blocked
/// would stall every wheel message on the desktop; a held lock means the wheel is not ours to take.
pub(super) fn pin_state_try() -> Option<MutexGuard<'static, PinState>> {
    PIN_STATE.try_lock().ok()
}

/// Whether a pin is on this process's screen — the copy the local loop, chrome and
/// `requests.rs::pinned` ask, and the alias `pin_is_up` in tests.
///
/// GOTCHA: two copies of one fact. `crate::app::seam::PIN_UP` is the tray/hook copy; detach clears
/// that one (`pin_detach.rs::detach_the_pinned_window`) so hovers resume, while this one stays
/// true because this process still draws the window. `publish_pin_up` writes both together apart
/// from that detach split.
static PIN_UP_HERE: AtomicBool = AtomicBool::new(false);

/// Generation of the latest take-up, bumped by every `install` (a swap included).
///
/// Read by `run_preview_window` without `PIN_STATE` to reset `pin_was_in_focus` on a new install,
/// so focus held by the previous pin is not read as the new pin's (`docs/tray.md`
/// `Pin Mode -> Out of Focus` close).
static PIN_INSTALLED: AtomicU64 = AtomicU64::new(0);

/// Count of pins taken up from no pin (`install` when state was not `Up`), and the
/// `presses_elsewhere` count at that take-up.
///
/// A swap into a standing pin keeps the count and its press baseline; a new pin ignores presses
/// that happened before it existed (`pin_lifecycle.rs::a_press_elsewhere_closes_the_pin`,
/// consumed by `run_preview_window`).
static PIN_TAKE_UPS: AtomicU64 = AtomicU64::new(0);
static PIN_PRESSES_AT_TAKE_UP: AtomicU64 = AtomicU64::new(0);

/// The take-up the pin that is up belongs to (see `PIN_INSTALLED`).
pub(super) fn pin_installed_generation() -> u64 {
    PIN_INSTALLED.load(Ordering::Acquire)
}

/// How many pins have been taken up from no pin at all (see `PIN_TAKE_UPS`).
pub(super) fn pin_take_up_generation() -> u64 {
    PIN_TAKE_UPS.load(Ordering::Acquire)
}

/// The `presses_elsewhere` count where the latest new pin was taken up (see
/// `PIN_PRESSES_AT_TAKE_UP`).
pub(super) fn pin_presses_at_take_up() -> u64 {
    PIN_PRESSES_AT_TAKE_UP.load(Ordering::Acquire)
}

/// Publish whether a pin is up to both copies (`PIN_UP_HERE`, then `crate::app::seam::PIN_UP` when
/// the window is attached) and wake the watchers on a transition.
///
/// CONTRACT: `PIN_UP` (tray/hook copy) is written `true` only while not detached — a detached
/// window left the tray's pin list at detach, and a file stepped into it (**Previous** in its own
/// caption) must not re-add it. `PIN_UP = false` is always written: a stale `true` in this
/// process's block reads as a pin up to the hook's pin gates (`the_pin_is_up`), dropping every
/// cold press for the rest of the run.
/// ORDER: `PIN_UP_HERE.swap` first, and its old value is the transition source. Any transition
/// calls `src/ui/preview_window/tick.rs::wake_pin_watchdog`; `false -> true` also resets the stall bound
/// (`src/ui/preview_window/tick.rs::note_pin_alive`) and wakes the Explorer hook (`app::seam::wake_tray`). A swap into a
/// standing pin (`true -> true`) wakes nothing.
fn publish_pin_up(up: bool) {
    let was_up = PIN_UP_HERE.swap(up, Ordering::AcqRel);
    if !up || !crate::app::detach::is_detached() {
        PIN_UP.store(up, Ordering::Release);
    }
    // GOTCHA: a held-back Explorer hook (`Pin Mode Only`, `Enable Preview` off) sleeps 500-1000 ms
    // in `app::seam::wait_for_the_tray` (`explorer_hook/main_loop.rs::held_back_sleep_ms`); a
    // wake only on a real transition answers the first pinned tick without charging every swap.
    if up != was_up {
        super::tick::wake_pin_watchdog();
        if up {
            // A new pin starts with a full stall bound, not the age of the last pin's last tick.
            super::tick::note_pin_alive();
        }
    }
    if up && !was_up {
        crate::app::seam::wake_tray();
    }
}

/// Whether a pin is on this screen (see `PIN_UP_HERE`).
pub(super) fn pin_is_up_here() -> bool {
    PIN_UP_HERE.load(Ordering::Acquire)
}

/// True while a pin take-up is in flight: the pin is being built and is not `Up` yet.
///
/// GOTCHA: consumers treat it as "a pin already". `requests.rs::hide_preview` refuses a hide while
/// `pinned() || pin_take_up_in_flight()`: the press that pins is followed on the hook thread by
/// hide-sending mouse/focus moves, and a hide taken now stops the animation the pin inherits
/// (frozen on the press frame). Also gates `hover_chrome.rs::sync` and the stray-player kill
/// (`event_loop.rs`).
static PIN_TAKE_UP_IN_FLIGHT: AtomicBool = AtomicBool::new(false);

/// Whether a pin is being taken up (see [`PIN_TAKE_UP_IN_FLIGHT`]).
pub(super) fn pin_take_up_in_flight() -> bool {
    PIN_TAKE_UP_IN_FLIGHT.load(Ordering::Acquire)
}

/// RAII guard holding `PIN_TAKE_UP_IN_FLIGHT` for its lifetime.
///
/// WHY a guard: a take-up that is dropped instead of built (the road refuses the pin, the window
/// goes while the file is read) clears the flag in `Drop`, so hovers' dismissals are not refused
/// for the rest of the run.
pub(super) struct PinnedTakeUp(());

impl PinnedTakeUp {
    /// Mark a take-up in flight until the returned guard drops.
    pub(super) fn begin() -> Self {
        PIN_TAKE_UP_IN_FLIGHT.store(true, Ordering::Release);
        Self(())
    }
}

impl Drop for PinnedTakeUp {
    fn drop(&mut self) {
        PIN_TAKE_UP_IN_FLIGHT.store(false, Ordering::Release);
    }
}

/// Test alias of `pin_is_up_here`: tests assert the copy this process draws by, the one that
/// outlives a detach, not the tray's `PIN_UP`.
#[cfg(test)]
pub(super) use pin_is_up_here as pin_is_up;

/// Whether a pin is up: the published copy (`crate::app::seam::PIN_UP`), readable by any
/// thread/process without a lock.
///
/// WHY published: the Explorer hook asks every tick and must not block behind a stopped preview
/// thread. Written after the state under `PIN_STATE` at both ends (`install` ->
/// `publish_pin_up(true)` while the guard is held; `end_pin` -> `publish_pin_up(false)` after the
/// state moved), so a reader that sees a pin up finds the pin rather than the tail of a take-down.
pub(crate) use crate::app::seam::PIN_UP;

/// One-shot per-block flag: a pin ended since the hook last read it (set by `end_pin`; cleared on
/// read by `take_pin_resumed`).
///
/// WHY: the Explorer hook reads it once per tick so the file the pin was on is read as a new hover
/// due at once (`hook_session.rs::reset_for_pin_resume`), not held back for the re-hover delay —
/// the pinned file is not a file the pointer left and came back to.
use crate::app::seam::PIN_RESUMED;

/// One-shot per-block flag: the pin that ended was handed off to another program rather than
/// closed by the user.
///
/// Set by `note_pin_handed_off` (callers: caption `OpenWith`/`OpenWithList` in `pin_input.rs`, and
/// the `OpenInDefaultApp`/`OpenWithList` rows in `pin_menu.rs::pin_menu_hand_off_release`;
/// `OpenPath` reveals the file, keeps the pin up and does not set it). Read by the Explorer hook
/// beside `PIN_RESUMED`: closed = pointer on something new; handed off = the hand left for another
/// program, so hovers stay suspended until the user's next input
/// (`hook_session.rs::reset_for_pin_resume`).
use crate::app::seam::PIN_HANDED_OFF;

/// Whether a pin ended since the last read, clearing the flag (see `PIN_RESUMED`).
pub(super) fn take_pin_resumed() -> bool {
    crate::app::seam::take_a_pin_flag(&PIN_RESUMED)
}

/// Mark that the pin whose end was asked for was handed off to another program, so the hook reads
/// the end as a hand-off rather than a close (see `PIN_HANDED_OFF`).
pub(super) fn note_pin_handed_off() {
    PIN_HANDED_OFF.store(true, Ordering::Release);
}

/// Whether the latest pin end was a hand-off, clearing the flag (see `PIN_HANDED_OFF`).
pub(crate) fn take_pin_handed_off() -> bool {
    crate::app::seam::take_a_pin_flag(&PIN_HANDED_OFF)
}

/// Put a pin up: the window, what it shows, and everything it holds (`PinState::Up`).
///
/// INVARIANT: state is written before it is published and before `install` returns — `PinState`
/// first, then `PIN_PRESSES_AT_TAKE_UP`/`PIN_TAKE_UPS` (first take-up only), `PIN_INSTALLED`
/// (every call) and `publish_pin_up(true)` — so a reader that sees `PIN_UP`/`pin_is_up_here` true can
/// lock `PIN_STATE` and find the pin.
/// CONTRACT for a swap over a standing pin (same window showing another file): `commands` carry
/// over (`std::mem::take` from the old `Up` — presses on the same window's caption); `walk`
/// carries over only when the new file is in the standing file's folder
/// (`pin_navigation::same_folder`), else starts fresh (dropping it would restart the playlist and
/// make **Previous** land on a file never shown); `keyboard` does NOT carry over (`None` — the
/// claim was the old file's and no press has asked for the new one, so
/// `pin_model.rs::pin_take_focus` re-decides on the next press).
pub(super) fn install(pin: PinnedPreview) {
    crate::app::afk::note_activity();
    // This process now shows a pin, not the hover it was taken up from.
    super::requests::note_the_shown_hover(None);
    if let Some(mut state) = pin_state() {
        let was_up = matches!(&*state, PinState::Up(_));
        let (commands, standing) = match &mut *state {
            PinState::Up(up) => (
                std::mem::take(&mut up.commands),
                Some((up.pin.path.clone(), up.walk.take())),
            ),
            _ => (VecDeque::new(), None),
        };
        let walk = standing
            .filter(|(path, _)| super::pin_navigation::same_folder(path, &pin.path))
            .and_then(|(_, walk)| walk);

        // Publish the volume button's wheel box with the pin so the first notch is answered
        // before the next tick republishes it (`pin_input.rs::publish_pin_volume_region`).
        super::pin_input::publish_pin_volume_region(Some(&pin));
        // The pace button's wheel box, same reason (`pin_input.rs::publish_pin_fps_region`).
        super::pin_input::publish_pin_fps_region(Some(&pin));
        // Publish the shown file for cross-process readers
        // (`crate::app::seam::publish_the_pinned_path`).
        crate::app::seam::publish_the_pinned_path(Some(pin.path.as_path()));
        let audio_card = super::pin_shows_an_audio_card(&pin);
        *state = PinState::Up(PinUp {
            pin,
            keyboard: None,
            commands,
            walk,
        });
        if !was_up {
            PIN_PRESSES_AT_TAKE_UP.store(crate::app::seam::presses_elsewhere(), Ordering::Release);
            PIN_TAKE_UPS.fetch_add(1, Ordering::AcqRel);
        }
        PIN_INSTALLED.fetch_add(1, Ordering::AcqRel);
        publish_pin_up(true);

        // Open the playlist band on a sound card when the setting asks for it, after the pin
        // stands: the toggle measures the card from the pin (`pin_playlist::open_for_the_card`).
        // `PIN_STATE` is held here, so the walk is asked again by the caller through
        // `pin_walk.rs::ask_the_bands_playlist` (which re-locks it).
        if audio_card {
            if let Some(pin) = state.pin() {
                super::pin_playlist::open_for_the_card(pin);
            }
        }
    }

    // Wake the Office worker after the pinned path is published: under `Until away` it spares the
    // engine family a local preview shows (`office_render/engines.rs::a_local_preview_shows_family`)
    // and must see the new file.
    crate::engines::office_render::wake();
}

/// Accessors over the `PIN_STATE` value: the pin's window state and session parts, nothing wider.
impl PinState {
    /// The pin's own state, or nothing where there is no pin.
    pub(super) fn pin(&self) -> Option<&PinnedPreview> {
        match self {
            PinState::Up(up) => Some(&up.pin),
            _ => None,
        }
    }

    /// The pin's window state mutably, or `None` when no pin is up.
    ///
    /// WHY `&mut`: every repaint/drag/tick mutation goes through here; a caller holding the borrow
    /// across a window call would hold `PIN_STATE` across a message pump (deadlock, see `PIN_STATE`).
    pub(super) fn pin_mut(&mut self) -> Option<&mut PinnedPreview> {
        match self {
            PinState::Up(up) => Some(&mut up.pin),
            _ => None,
        }
    }

    /// Whether a pin is up (test-only phase check).
    #[cfg(test)]
    fn is_up(&self) -> bool {
        self.pin().is_some()
    }

    /// The pin's keyboard-claim slot, or `None` when no pin is up.
    ///
    /// Callers: `give_the_keyboard_back` (collapse takes the claim while the pin stays `Up`),
    /// `pin_claims_the_keyboard` (reads it), and the tests' `keyboard()` helper.
    fn keyboard_mut(&mut self) -> Option<&mut Option<PinKeyboard>> {
        match self {
            PinState::Up(up) => Some(&mut up.keyboard),
            _ => None,
        }
    }

    /// The walk the pin is standing on, or `None` when it holds none.
    ///
    /// WHY borrowed, not cloned: read every tick and press (`pin_walk.rs::pin_walk_anchor`,
    /// `pin_playlist.rs`), and a `PinStep` carries the folder's whole order list.
    pub(super) fn walk(&self) -> Option<&PinStep> {
        match self {
            PinState::Up(up) => up.walk.as_ref(),
            _ => None,
        }
    }

    /// The walk slot mutably, or `None` when no pin is up.
    ///
    /// Callers: `pin_install.rs::install_pinned_media` (writes the swapped file's walk via
    /// `pin_walk.rs::install_walk`), `pin_walk.rs::take_pin_walk` (steps past an unshowable file)
    /// and `pin_walk.rs::pin_walk_synced_its_playlist` (writes the answered order).
    pub(super) fn walk_mut(&mut self) -> Option<&mut Option<PinStep>> {
        match self {
            PinState::Up(up) => Some(&mut up.walk),
            _ => None,
        }
    }

    /// Why the last pin ended, where one has ended.
    #[cfg(test)]
    fn reason(&self) -> Option<Reason> {
        match self {
            PinState::Ending(reason) => Some(*reason),
            _ => None,
        }
    }

    /// Drain every command the chrome left, oldest first; empty when no pin is up.
    ///
    /// WHY drain all per tick: `src/ui/preview_window/pin_geometry.rs::pin_command_request` takes
    /// the whole batch in one pass — all caret moves are consumed, and a key held down repeats
    /// faster than a page is drawn, so one command per tick would keep the caret moving after the
    /// hand let go — then answers at most one non-caret command and returns the rest
    /// (`return_pin_commands`).
    fn take_commands(&mut self) -> Vec<PinCommand> {
        match self {
            PinState::Up(up) => up.commands.drain(..).collect(),
            _ => Vec::new(),
        }
    }

    /// Put back commands a tick did not answer, ahead of the queue and in their original order.
    ///
    /// CONTRACT: each command goes to the front in reverse, so the batch keeps its order and stays
    /// older than commands queued since; bounded to `PIN_COMMANDS_MAX` by dropping the newest
    /// (back) when full (the queue is oldest-first: `ask_pin` pushes back and drops the front).
    /// No-op unless `PinState::Up`.
    /// WHY: `src/ui/preview_window/pin_geometry.rs::pin_command_request` answers at most one
    /// non-caret command per tick and returns the rest, so two `Next` presses walk two files over
    /// two ticks.
    fn return_commands(&mut self, commands: Vec<PinCommand>) {
        if let PinState::Up(up) = self {
            for command in commands.into_iter().rev() {
                if up.commands.len() >= PIN_COMMANDS_MAX {
                    up.commands.pop_back();
                }
                up.commands.push_front(command);
            }
        }
    }

    /// Take this pin down for `reason`, returning what the caller's window work still needs.
    ///
    /// CONTRACT: on `PinState::Up`, moves the whole `PinUp` out into `PinState::Ending(reason)` and
    /// returns its keyboard claim and `was_up: true`; `Ending` has no field to hold the claim or
    /// the command queue, so a pin that is over cannot still own either. On any other state, still
    /// records `Ending(reason)` (overwriting an earlier reason) and returns `was_up: false` — a
    /// racing second end must not clear or keep a claim the first one returned (see [`PinEnded`]).
    /// ORDER: the published wheel boxes are cleared before the state moves.
    fn end(&mut self, reason: Reason) -> PinEnded {
        // Published wheel boxes (volume and pace) go with the pin, before the state moves: the
        // wheel hook reads them lock-free (`crate::app::seam::PIN_VOLUME_REGION`,
        // `PIN_FPS_REGION`), and a stale box takes notches meant for whatever is behind it.
        super::pin_input::clear_pin_volume_region();
        super::pin_input::clear_pin_fps_region();
        let PinState::Up(mut up) = std::mem::replace(self, PinState::Ending(reason)) else {
            // Not Up: already over (or never up). Record the reason rather than refuse it; racing
            // `end_pin` calls are normal — the watchdog's `Reason::Hung` races the loop's own end
            // road — and this second call must not touch a claim the first already returned.
            *self = PinState::Ending(reason);
            return PinEnded {
                was_up: false,
                keyboard: None,
            };
        };

        up.commands.clear();
        PinEnded {
            was_up: true,
            keyboard: up.keyboard,
        }
    }
}

/// What `PinState::end` took with the pin, for the window work that follows.
///
/// CONTRACT: `was_up && keyboard.is_some()` hands the keyboard back via [`hand_keyboard_back`];
/// `was_up && keyboard.is_none()` still calls [`make_the_window_unfocusable_again`] (restore the
/// preview window's `WS_EX_NOACTIVATE`) and [`give_back_a_foreground_that_is_ours`];
/// `was_up == false` does no window work — the road that actually ended the pin already did it.
/// Two fields, not one optional, because "the pin held no claim" and "no pin was up" are
/// different answers.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
struct PinEnded {
    /// `true` only on the call that moved `PinState::Up` out.
    was_up: bool,
    /// The claim that call took off the pin, if the pin held one.
    keyboard: Option<PinKeyboard>,
}

/// Record the pin's keyboard claim and the window it came from, only once Windows confirms focus.
///
/// CONTRACT: `arrived == false` leaves any existing claim untouched; `arrived == true` writes
/// `Some(PinKeyboard { behind })` when the pin is `Up`. Callers report the OS answer, never the
/// ask: the foreground lock refuses routine `SetForegroundWindow`/`SetFocus` asks, and a claim
/// written on the ask would hold a keyboard never granted and a stale `behind` to hand back.
/// XREF: callers `src/ui/preview_window/pin_model.rs::pin_take_focus` and
/// `pin_take_the_caret`; the answer is `pin_is_focused()` (`GetFocus() == pinned_window()`).
/// WHY one `Option<PinKeyboard>` field under one lock: a window procedure re-entered by
/// `SetFocus`/`SetForegroundWindow` must never observe the window handle without the claim.
pub(super) fn take_keyboard(behind: isize, arrived: bool) {
    if !arrived {
        return;
    }

    if let Some(mut state) = pin_state() {
        if let PinState::Up(up) = &mut *state {
            up.keyboard = Some(PinKeyboard { behind });
        }
    }
}

/// Drop the pin's keyboard claim and its `behind` target on deactivation (`WM_ACTIVATE`
/// `WA_INACTIVE` → `src/ui/preview_window/pin_model.rs::pin_release_focus`): the user is in
/// another window, so there is nothing to hand the keyboard back to.
pub(super) fn release_keyboard() {
    if let Some(mut state) = pin_state() {
        if let PinState::Up(up) = &mut *state {
            up.keyboard = None;
        }
    }
}

/// Queue a command for the preview loop (`PinUp::commands`); no-op unless `PinState::Up`.
///
/// CONTRACT: bounded to `PIN_COMMANDS_MAX`; when full the oldest (front) is dropped so the
/// latest intent survives.
pub(super) fn ask_pin(command: PinCommand) {
    if let Some(mut state) = pin_state() {
        if let PinState::Up(up) = &mut *state {
            if up.commands.len() >= PIN_COMMANDS_MAX {
                up.commands.pop_front();
            }
            up.commands.push_back(command);
        }
    }
}

/// Test-only: return the oldest queued command.
///
/// GOTCHA: drains the whole queue through `PinState::take_commands` and returns its first item;
/// any other queued commands are discarded. Tests with more than one command use
/// `take_pin_commands`.
#[cfg(test)]
pub(super) fn take_pin_command() -> Option<PinCommand> {
    pin_state()?.take_commands().into_iter().next()
}

/// Drain every command queued since the last tick, oldest first (`PinState::take_commands`);
/// empty when no pin is up.
pub(super) fn take_pin_commands() -> Vec<PinCommand> {
    pin_state()
        .map(|mut state| state.take_commands())
        .unwrap_or_default()
}

/// Hand a tick's unanswered commands back to the pin's queue (`PinState::return_commands`);
/// no-op when no pin is up.
pub(super) fn return_pin_commands(commands: Vec<PinCommand>) {
    if let Some(mut state) = pin_state() {
        state.return_commands(commands);
    }
}

/// How the pin's windows are hidden and on which thread, as owed by `end_pin`.
///
/// WHY the hide is returned rather than done inside `end_pin`: only the loop's own tick may
/// call its windows directly; the watchdog has given up on that thread and must not wait on it.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinHide {
    /// The loop's own tick: the returned `PreviewMessage::Hide` hides the pin windows as part of
    /// the ordinary take-down.
    WithTheTakeDown,
    /// Watchdog (`Reason::Hung`): the caller spawns `PinWindow::hide_pin_windows` on a thread of
    /// its own.
    OnItsOwnThread,
}

/// Take a pin down from one of the two ends, on the window that end may act on.
///
/// One teardown list for every exit: state and its held items first, then the claim-dependent
/// window work (only when `ended.was_up`), then the state-independent cleanup (subtitles,
/// following band, document mode, `PIN_RESUMED`, `end_pin_beside_the_state`, published seam
/// facts, bubble per exit road). `PinHide` says who hides the pin windows.
///
/// INVARIANT: no `PIN_STATE` guard is held across a window call. `ReleaseCapture` re-enters this
/// thread's window proc with `WM_CAPTURECHANGED` → `pin_capture_lost` → `pin_state()`;
/// `SetFocus`/`SetForegroundWindow` re-enter it with `WM_ACTIVATE` → `pin_release_focus` →
/// `release_keyboard()`. A guard held across either deadlocks on the non-reentrant mutex. The
/// claim is moved out under the lock (`ended`) and handed back after it drops.
///
/// WHY the poisoned lock is read through here (the one place): a thread that unwound
/// mid-teardown left the pin up holding its keyboard, and refusing a poisoned lock would leave a
/// pin that can never be taken down.
pub(super) fn end_pin(reason: Reason, window: &dyn PinWindow) -> PinHide {
    let hwnd = window.hwnd();
    let exit = reason.exit();
    crate::app::afk::note_activity();
    note_pin_trace!(
        "pin end {:?} own {} path {}",
        reason,
        super::pin_lifecycle::pin_is_its_own_window() as u8,
        super::pinned_path()
            .as_deref()
            .map(super::pin_trace::path_name)
            .unwrap_or_else(|| "-".to_string()),
    );

    // Pointer before state, loop road only (`may_release_pointer`): `ReleaseCapture`
    // synchronously re-enters this thread's window proc with `WM_CAPTURECHANGED` →
    // `pin_capture_lost`, which looks the pin up. Capture is per-thread; the watchdog's thread
    // releasing would drop another window's press instead.
    if exit.may_release_pointer() && hwnd != 0 {
        window.release_capture(hwnd);
    }

    // Whole `PinUp` moves out under one lock; the guard drops at the end of this statement,
    // before any window call below.
    let ended = PIN_STATE
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
        .end(reason);
    super::pin_info_panel::hide();

    if ended.was_up {
        super::requests::note_the_shown_hover(None);
        match ended.keyboard {
            // Hand back outside the lock: `SetFocus`/`SetForegroundWindow` re-enter this thread's
            // window proc (`WM_ACTIVATE` asks for the pin lock).
            Some(keyboard) => hand_keyboard_back(&keyboard, hwnd, window),
            // Claim-less pin still owes the preview window its non-activating style back; no
            // `set_focus(0)` first because a claim is only written on Windows' focus answer
            // (`take_keyboard`), so holding none means focus is not ours.
            None => {
                make_the_window_unfocusable_again(hwnd, window);
                // Also hand back any foreground still on a window of ours: having no claim does
                // not mean the user's focus is not on our step player (see
                // `give_back_a_foreground_that_is_ours`).
                if super::pin_trace::wanted() {
                    note_pin_trace!(
                        "pin end held no keyboard, giving back a foreground of ours above={}",
                        super::pin_trace::what_is_above(HWND(hwnd as *mut _))
                    );
                }
                give_back_a_foreground_that_is_ours(hwnd, window);
            }
        }
    }
    // `ended.was_up == false` (racing second end): the road that ended the pin already did the
    // claim-dependent window work above; this call only finishes the stateless cleanup below
    // (see `two_roads_racing_on_one_pin_end_it_once`).

    // Drop any still-running subtitle extraction: it is a whole-film read asked only for the
    // pinned window (`subtitle_files::keep_extraction_for` marks it dropped; its thread kills
    // the child on the next poll).
    subtitle_files::keep_extraction_for(None);

    // `pin_lifecycle::forget_the_following_band`: the following topmost band is the pin's own
    // answer; left set, the next pin would hold the band before any press decided it.
    super::pin_lifecycle::forget_the_following_band();
    publish_pin_up(false);
    // Reset `PIN_DOCUMENT_FULL` to the setting's default
    // (`pin_lifecycle::forget_the_pins_document_mode`). Repin-safe: a repin ends the pin first and
    // notes its next mode later, at promotion, into `PIN_FULL_MODE_NEXT` (`begin_a_take_up`
    // consumes it), so this cannot overwrite an owed take-up mode.
    super::pin_lifecycle::forget_the_pins_document_mode();
    // The Explorer hook reads `crate::app::seam::PIN_RESUMED` as "the pointer is on something
    // new": the pinned file is a fresh hover due at once, not after the re-hover delay.
    PIN_RESUMED.store(true, Ordering::Release);

    // Everything the pin owned outside `PIN_STATE` belongs to other owners (planner jobs, bubble
    // drag latches/box request, held frames, caches, playlist, bubble stream, film host, menu
    // window, handovers); `pin_lifecycle::end_pin_beside_the_state` clears them on both exit
    // roads with no `PIN_STATE` guard held.
    super::end_pin_beside_the_state();

    // Pin-published seam facts, read lock-free by the hooks, go whichever end brought the pin
    // down. A stale box left here shadows or answers for the next pin (e.g. a detached viewer's
    // `PIN_WINDOW_BOX` refusing clicks for the rest of the run; see `crate::app::seam::PIN_WINDOW_BOX`
    // and `the_pin_block`).
    crate::app::seam::PIN_WINDOW_BOX.publish(None);
    crate::app::seam::PIN_ZOOM_REGION.publish(None);
    crate::app::seam::MODELS_BAND.publish(None);
    crate::app::seam::PIN_PLAYLIST_BAND.publish(None);
    crate::app::seam::publish_pin_buttons([None; crate::app::seam::PIN_BUTTONS]);
    crate::app::seam::publish_pin_key_owner(0, 0);
    crate::app::seam::publish_pin_always_on_top(false);
    crate::app::seam::publish_the_pin_follows_the_listing(false);
    crate::app::seam::PIN_MENU_HWND.store(0, Ordering::Release);

    // Capture the bubble HWND before either arm clears it: Loop hides and destroys on this
    // thread; Watchdog hands it to a spawned thread so nothing waits on the stopped loop.
    let bubble = crate::app::seam::PIN_BUBBLE_HWND.load(Ordering::Acquire);

    match exit {
        PinExit::Loop => {
            // Loop road: the ordinary take-down hides the pin windows (`PinHide::WithTheTakeDown`);
            // the bubble is hidden and destroyed here because `PreviewMessage::Hide` does not touch
            // it, and a bubble left up with no pin state would never be taken away. Re-created by
            // the next collapse (`pin_bubble::pin_bubble_window`).
            window.hide_pin_bubble();
            window.destroy_pin_bubble();
            crate::app::seam::PIN_BUBBLE_HWND.store(0, Ordering::Release);
            PinHide::WithTheTakeDown
        }
        PinExit::Watchdog => {
            // Watchdog road: hide the bubble on a spawned thread from the captured handle, because
            // the loop thread is not answering and nothing here may wait on it.
            if bubble != 0 {
                std::thread::spawn(move || {
                    super::pin_bubble::hide_this_bubble_window(bubble);
                });
            }
            // Post, never send: a slow (not dead) loop must not be waited on, and it releases its
            // capture when it reads `WM_PIN_RELEASE_POINTER`.
            if hwnd != 0 {
                window.post(hwnd, WM_PIN_RELEASE_POINTER);
            }
            super::pin_bubble::retire_the_bubble_window(false);
            PinHide::OnItsOwnThread
        }
    }
}

/// Return the pin's keyboard claim to the window behind while the pin itself stays up (collapse).
///
/// Takes the claim out under `PIN_STATE` (`keyboard_mut().take()`) so the pin is left `Up` with no
/// claim, then runs the same hand-back as `end_pin` outside the lock (`hand_keyboard_back`). The
/// pin stays claim-less until a press takes it again (`pin_take_focus` via `restore_pin`).
pub(super) fn give_the_keyboard_back(window: &dyn PinWindow) {
    let keyboard = pin_state().and_then(|mut state| match state.keyboard_mut() {
        Some(keyboard) => keyboard.take(),
        None => None,
    });

    if let Some(keyboard) = keyboard {
        // Trace text separates a collapse from an end in a run; `hand_keyboard_back` traces the
        // hand-back itself.
        if super::pin_trace::wanted() {
            let hwnd = window.hwnd();
            note_pin_trace!(
                "pin collapse hands the keyboard back from={:?} behind={:?} pin above={}",
                keyboard.behind,
                pin_lifecycle::the_window_behind(keyboard.behind, hwnd),
                super::pin_trace::what_is_above(HWND(hwnd as *mut _))
            );
        }
        hand_keyboard_back(&keyboard, window.hwnd(), window);
    }
}

/// Hand the pin's keyboard back to the window behind it: drop focus, restore the style, set
/// foreground on the resolved destination.
///
/// ORDER: `set_focus(0)` before `set_focusable(hwnd, false)` — a window made non-activating while
/// it still holds the focus is left in a state Windows does not expect.
/// CONTRACT: destination is resolved once, after the style change, by
/// `pin_lifecycle::the_window_behind(keyboard.behind, hwnd)` (rejects dead windows and any window
/// of ours via `pin_lifecycle::a_window_of_ours`, falls back to `front_ordinary_window(hwnd)`); a
/// destination that is dead or ours makes `SetForegroundWindow` fail and leaves the foreground on
/// a window of ours — nothing hovers, publishes a pin or answers the pointer until the user
/// clicks the listing. `keyboard.behind == 0` skips resolution and hands back nothing, as does a
/// `0` destination from the resolver (no ordinary window behind).
/// GOTCHA: `set_focusable(hwnd, false)` re-adds `WS_EX_NOACTIVATE` to the preview window only;
/// `src/ui/preview_window/pin_model.rs::pin_set_focusable` skips `real_pin_window()` on
/// `focusable == false` on purpose (the kept real pin window must stay click-activatable).
fn hand_keyboard_back(keyboard: &PinKeyboard, hwnd: isize, window: &dyn PinWindow) {
    if hwnd == 0 {
        return;
    }

    window.set_focus(0);
    window.set_focusable(hwnd, false);

    // Resolve after the style write and once: the trace line and the `set_foreground` call must
    // name the same window, and `the_window_behind` walks the z-order.
    let behind = if keyboard.behind != 0 {
        pin_lifecycle::the_window_behind(keyboard.behind, hwnd)
    } else {
        0
    };
    if super::pin_trace::wanted() {
        note_pin_trace!(
            "pin hand_back from={:?} behind={:?} pin above={}",
            keyboard.behind,
            behind,
            super::pin_trace::what_is_above(HWND(hwnd as *mut _))
        );
    }

    if behind != 0 {
        window.set_foreground(behind);
    }
}

/// Restore `WS_EX_NOACTIVATE` on the preview window when a pin ends holding no keyboard claim.
///
/// Called only from `end_pin`'s claim-less arm (`was_up && keyboard.is_none()`). No `set_focus(0)`
/// first: a claim is written only on Windows' confirmation of focus (`take_keyboard`), so no
/// claim means focus is not ours. A collapsed pin that still had a claim went through
/// [`give_the_keyboard_back`] → [`hand_keyboard_back`], which already restored the style.
/// WHY: the preview window is a `WS_EX_TOOLWINDOW | WS_EX_TOPMOST` layered `WS_POPUP` made
/// focusable for the pin (`pin_set_focusable(..., true)`); left focusable while hidden it is
/// reused for hovers, where a click on it, Alt+Tab, or a `SetForegroundWindow` from elsewhere can
/// move the caret out of what the user is typing in.
/// GOTCHA: `pin_set_focusable(hwnd, false)` is a no-op for the kept real pin window
/// (`real_pin_window()`); do not remove that skip — stamping `WS_EX_NOACTIVATE` there would stop
/// every later click from activating the pin.
fn make_the_window_unfocusable_again(hwnd: isize, window: &dyn PinWindow) {
    if hwnd == 0 {
        return;
    }

    window.set_focusable(hwnd, false);
}

/// Hand the foreground back when a pin ends with no claim but the window in front is one of ours.
///
/// WHY separate from a claim-based hand-back: a step begins the next film's player with its window
/// activated, deactivating the pin and dropping its claim (`WM_ACTIVATE` →
/// `src/ui/preview_window/pin_model.rs::pin_release_focus` → `release_keyboard`); the player then
/// gives the foreground back to the window the launch found in front, which is a window of ours
/// (the pin's own, or the preview window when the pin is drawn there; see
/// `pin_lifecycle::a_foreground_to_give_back`). A pin closed after a step therefore holds no claim
/// yet a window of ours is still in front; without this its window goes down with the foreground
/// on it and nothing hovers or publishes a pin until the user clicks the listing.
/// CONTRACT: acts only when `window.foreground()` is ours (`pin_lifecycle::a_window_of_ours`: this
/// process or a recorded player). Destination is `pin_lifecycle::the_window_behind(front, hwnd)`;
/// `set_foreground` is called only when it is non-zero and different from `front`. A foreign
/// foreground is left alone — the user's click put it there, and re-asking would raise a window
/// over them.
fn give_back_a_foreground_that_is_ours(hwnd: isize, window: &dyn PinWindow) {
    let front = window.foreground();
    if !pin_lifecycle::a_window_of_ours(HWND(front as *mut _)) {
        return;
    }

    let behind = pin_lifecycle::the_window_behind(front, hwnd);
    // Trace front and resolved destination; `-> 0x0` means no ordinary window behind the pin
    // (often a bare desktop, not a failure).
    note_pin_trace!(
        "pin end gives the foreground back {:?} -> {:?}",
        front,
        behind
    );

    if behind != 0 && behind != front {
        window.set_foreground(behind);
    } else if super::pin_trace::wanted() {
        // Trace the keep-where-it-is branch too; `-> 0x0` above is as often a desktop with no
        // ordinary window behind the pin as the fault still being there.
        note_pin_trace!(
            "pin end keeps the foreground where it is front={:?} behind={:?} pin above={}",
            front,
            behind,
            super::pin_trace::what_is_above(HWND(hwnd as *mut _))
        );
    }
}

/// Whether the pin holds its own record of the keyboard: written only when Windows confirmed focus
/// (`take_keyboard`); cleared on deactivation (`release_keyboard`), on pin end, and by every
/// `install` (never carried over a pin or swap).
///
/// Not the live caret question — that is `src/ui/preview_window/pin_model.rs::pin_is_focused`
/// (`GetFocus() == pinned_window()`). Claimed-but-not-focused means the pin lost focus without the
/// claim being dropped; consumers pair the two:
/// `src/ui/preview_window/pin_chrome_layout.rs::pin_keyboard_wanted_back` re-asks for the keyboard,
/// `the_pin_asks_the_pointer` keeps the fast tick.
pub(super) fn pin_claims_the_keyboard() -> bool {
    pin_state().is_some_and(|mut state| state.keyboard_mut().is_some_and(|held| held.is_some()))
}

/// Test-only alias of `pin_claims_the_keyboard` for `preview_window` tests, which have no live
/// desktop caret to ask.
#[cfg(test)]
pub(super) fn pin_holds_a_keyboard() -> bool {
    pin_claims_the_keyboard()
}

/// Test-only: take any `PinState::Up` out to `PinState::Down`, publish `PIN_UP=false`, and hand
/// the `PinnedPreview` back so a test can restore it (`stand_pin(Some(..))`) afterwards.
///
/// Counterpart to `stand_pin`; returns `None` when no pin is up. Does not clear the published
/// wheel boxes (the `None` arm of `stand_pin` does).
#[cfg(test)]
pub(super) fn take_pin_for_a_test() -> Option<PinnedPreview> {
    pin_state().and_then(|mut state| {
        let PinState::Up(up) = std::mem::replace(&mut *state, PinState::Down) else {
            return None;
        };
        publish_pin_up(false);
        Some(up.pin)
    })
}

/// Test-only: stand a pin up through `install`, or put the slot `Down` and publish `PIN_UP=false`.
///
/// Always clears `PIN_FRONT_OWED` first: an armed front is the test's to give back, and a test
/// that does not arm it must start without it (`pin_lifecycle::arm_pin_to_the_front`).
#[cfg(test)]
pub(super) fn stand_pin(pin: Option<PinnedPreview>) {
    // An armed front is the test's to give back; every test that does not arm it starts without it.
    super::PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    match pin {
        // `install` also publishes the wheel boxes the hook reads (`crate::app::seam::PIN_VOLUME_REGION`,
        // `PIN_FPS_REGION`), so a notch can be handed to the hook without a loop tick.
        Some(pin) => install(pin),
        None => {
            super::pin_input::clear_pin_volume_region();
            super::pin_input::clear_pin_fps_region();
            if let Some(mut state) = pin_state() {
                *state = PinState::Down;
                publish_pin_up(false);
            }
        }
    }
}

/// Test-only: write the standing pin's walk (`PinUp::walk`) when a pin is up.
///
/// Companion to `stand_pin`: `install` carries a walk only from a standing file in the same
/// folder (`same_folder`, see `install`), so tests that need a walk on another take-up set it
/// here after standing the pin.
#[cfg(test)]
pub(super) fn stand_pin_walk(walk: Option<PinStep>) {
    if let Some(mut state) = pin_state() {
        if let Some(held) = state.walk_mut() {
            *held = walk;
        }
    }
}

/// The single mutex serializing every test that touches `preview_window`'s shared process state,
/// real windows, or player records; take it only through
/// `src/ui/preview_window/tests.rs::the_room_to_itself`.
///
/// Shared state that forces it: `CURRENT_MEDIA`; the pin slot and its published flags (`PIN_STATE`,
/// `PIN_UP_HERE` / `crate::app::seam::PIN_UP`, via `stand_pin`/`pin_state`/`pinned()`); the pin
/// drag press published by `src/ui/preview_window/pin_drag.rs::publish_pin_media_press`; every
/// window a test of this process makes; and the player records `VIDEO_PID`, `VIDEO_HWND` and
/// `src/ui/preview_window/ffplay_window.rs::PLAYER_MONITOR` (fields `player_before_show`,
/// `window_to_unlist`, `suspended_players`, `process_image`, `player_images`).
///
/// CONTRACT: a test that writes any of those, merely reads them, makes a window of this process,
/// or calls a pass that enumerates desktop windows by pid/class takes this lock on the first line
/// of its body, before touching that state. Reads need it too: `show_preview` returns early while
/// a pin is up (`pinned()`), so a hover test reads whatever pin a neighbour left.
/// WHY windows share it: a film window is found by pid and class, and
/// `ffplay_window::style_the_window_before_the_show` / `unlist_the_awaited_window` take the first
/// window of the pid wearing the film class (`films_window_class_for`: `A_FILMS_WINDOW_CLASS`
/// `"mpv"` / `SDL_FILMS_WINDOW_CLASS` `"SDL_app"`; test stand-ins
/// `ffplay_window::tests::a_film_window_of_the_tests_own` use `"mpv"`), so two tests holding a
/// window each style each other's and both fail.
/// WHY one mutex, not one per module: this lock lives beside the pin slot it guards and both
/// `preview_window` and `pin_window` tests reach it by path; a second mutex over the same state
/// serializes nothing — each test believing it is alone with the pin is not.
/// INVARIANT: never lock `PIN_TESTS_ONE_AT_A_TIME` directly — `the_room_to_itself` wraps it with a
/// non-re-entrance assertion (a second take on the same thread would deadlock `std::sync::Mutex`),
/// poison read-through (`into_inner`: the lock holds only test order, not state), and the
/// leftover-window tripwire.
/// CONTRACT: a test that stands a pin up takes it down again (`take_pin_for_a_test`,
/// `stand_pin(None)`) before releasing the lock; otherwise the next test reads leftover state
/// (an order dependence that flakes under load). Tests touching none of the above take nothing.
#[cfg(test)]
pub(super) static PIN_TESTS_ONE_AT_A_TIME: Mutex<()> = Mutex::new(());

#[cfg(test)]
mod tests;
