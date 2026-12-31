//! Input state read once per tick for the Explorer hook: three mouse buttons, keyboard keys, and
//! navigation a tick may treat as listing movement.
//!
//! GOTCHA: `GetAsyncKeyState`'s press bit (bit 0) is spent by the first read of a key, whichever
//! thread reads it — two readers on two threads mean one sees a press and the other sees none,
//! nondeterministically. Hence one reader per key.

use super::*;

/// Left, right and middle mouse buttons read in one `GetAsyncKeyState` pass.
///
/// Buttons are deliberate input even with no pointer movement: a double-click's folder change is
/// user navigation, not a background change to wait out.
///
/// The left button is kept apart (index 0) and published for the pin's press handling: a drag
/// starts on a press, never a right-button press; the preview thread reads the published state
/// rather than the key, which would spend the press bit (see `publish_pin_media_press`,
/// `settle_pinned_engine_press`, `src/ui/preview_window/pin_drag.rs`).
///
/// GOTCHA: the combined press-bit pass is the only `GetAsyncKeyState` reader of these buttons;
/// `pin_drag::the_left_button_is_down_now` and
/// `src/ui/preview_window/f3d_player.rs::the_drags_button_is_down` read `GetKeyState` levels
/// (spends nothing, so they never steal the press bit this pass owns).
#[derive(Clone, Copy, Default)]
pub(super) struct MouseButtons {
    /// Whether any of the three is down (`0x8000`) or was just pressed; read by the page-drag hold
    /// and press-end settle.
    pub(super) active: bool,
    /// Whether any of them had a fresh press bit (`0x0001`) since the previous pass: the transition
    /// a folder change is told apart from a held key by.
    pub(super) pressed: bool,
    /// Whether a pick button (one of left/right/middle, excluding any button the pin key is bound
    /// to) was freshly pressed since the previous pass (`a_press_is_a_pick_button`).
    ///
    /// Polled press bit: held-back ticks early-continue before the hover mouse pass so it is not
    /// consumed there; a pinned tick's click witness comes from the mouse-hook event instead
    /// (`app::seam::click_ticket`), and the first pinned tick discards this bit.
    pub(super) picked: bool,
    /// Whether the left button alone is down (`0x8000`).
    left_down: bool,
    /// Whether the left button alone had a fresh press (LSB or synthesized rising edge).
    left_pressed: bool,
}

/// `LEFT_BUTTON` prior-state encoding: `NOT_READ` (0, no pass yet), `UP` (1), `DOWN` (2).
const NOT_READ: u8 = 0;
const UP: u8 = 1;
const DOWN: u8 = 2;

static LEFT_BUTTON: AtomicU8 = AtomicU8::new(NOT_READ);

/// Read all three buttons in one pass; index 0 is the left button.
/// CONTRACT: `mouse_press_buttons` keeps left first — index (not key) distinguishes the left
/// button for the separate left fields and pin-press publication.
pub(super) fn mouse_buttons() -> MouseButtons {
    let mut state = MouseButtons::default();
    // The pin key's bound mouse button is the pin key, not a pick click: the press that raised a pin
    // can still sit in the polled press bit on the first pinned tick after `PIN_UP` (pins are raised
    // between ticks), and reading it as a pick would lower the pin behind the listing or cut the
    // arrival hold to a pick's grace. The mouse-hook click event already excludes a pin-key button
    // (`a_press_is_a_pick_button`).
    let pin_mouse_buttons = mouse_press_buttons().map(|key| {
        let vk = key.0 as i32;
        if crate::shell::key_input::a_mouse_button_is_the_pin_key(vk) {
            vk
        } else {
            0
        }
    });

    for (index, &key) in mouse_press_buttons().iter().enumerate() {
        let raw = unsafe { GetAsyncKeyState(key.0 as i32) as u16 };
        let pressed = (raw & 0x0001) != 0;

        if is_pressed_or_down_state(raw) {
            state.active = true;
        }
        if pressed {
            state.pressed = true;
            if a_press_is_a_pick_button(key, &pin_mouse_buttons) {
                state.picked = true;
            }
        }
        if index == 0 {
            let down = is_key_down_state(raw);
            // GOTCHA: `GetAsyncKeyState`'s press bit can be missing on a press (seen on the tick after a
            // click in Explorer or the pin's listing); the first press after the pin is clicked is what a
            // demote waits on. The high-bit down state is reliable every tick, so synthesize a press on an
            // up -> down edge (`down && before == UP`); the first tick (`NOT_READ`) never counts.
            let before = LEFT_BUTTON.swap(if down { DOWN } else { UP }, Ordering::Relaxed);
            let came_up = down && before == UP;
            if came_up {
                state.pressed = true;
            }
            state.left_down = down;
            state.left_pressed = pressed || came_up;
        }
    }

    state
}

/// System double-click interval (`GetDoubleClickTime`), milliseconds — the same window Explorer
/// uses to open a folder on double-click.
/// CONTRACT: wider would call a press the shell already counts part of a gesture a pick; narrower
/// would call a gesture's second press its own pick (`PinUpdateWatch::press_is_a_pick`,
/// `src/shell/explorer_hook/pin_watch.rs`).
pub(super) fn double_click_ms() -> u64 {
    u64::from(unsafe { GetDoubleClickTime() })
}

/// Enter (focused-item open) key state as `(active/held-or-pressed, fresh press)`: drives folder
/// changes with no pointer input.
pub(super) fn activation_key_input_state() -> (bool, bool) {
    key_input_state(&[VK_RETURN])
}

pub(super) fn key_input_state(
    keys: &[windows::Win32::UI::Input::KeyboardAndMouse::VIRTUAL_KEY],
) -> (bool, bool) {
    unsafe {
        let mut active = false;
        let mut pressed = false;
        for &key in keys {
            let state = GetAsyncKeyState(key.0 as i32) as u16;
            if is_pressed_or_down_state(state) {
                active = true;
            }
            if (state & 0x0001) != 0 {
                pressed = true;
            }
        }

        (active, pressed)
    }
}

pub(super) fn folder_probe_interval_ms(preview_active: bool) -> u64 {
    if preview_active {
        FOLDER_PROBE_MS
    } else {
        IDLE_FOLDER_PROBE_MS
    }
}

pub(super) fn is_key_down_state(state: u16) -> bool {
    (state & 0x8000) != 0
}

pub(super) fn is_key_down(vk: i32) -> bool {
    unsafe { is_key_down_state(GetAsyncKeyState(vk) as u16) }
}

pub(super) fn is_explorer_navigation_shortcut_key(
    key_vk: i32,
    alt_down: bool,
    ctrl_down: bool,
) -> bool {
    key_vk == VK_BACK_CODE
        || (alt_down
            && matches!(
                key_vk,
                key if key == VK_LEFT.0 as i32 || key == VK_RIGHT.0 as i32 || key == VK_UP.0 as i32
            ))
        || (ctrl_down && key_vk == VK_T_CODE)
}

/// One keyboard poll's navigation reading.
/// - `active`: navigation key or type-ahead key held or pressed since the previous poll (held
///   keys report forever).
/// - `pressed`: fresh press transition only — a folder change uses it to tell a new press from
///   keys left over from opening the folder (`keyboard_navigation_press_seq`,
///   `src/shell/explorer_hook/main_loop.rs`).
/// - `shortcut`: Explorer's own navigation asked for (Backspace, arrow under Alt, Ctrl+T) —
///   acted on rather than waited out (`is_explorer_navigation_shortcut_key`).
///
/// No pinned-window arrows here: an arrow the pin answers is routed by Windows to the pin's
/// window as a message and handled by `pinned_key_command`
/// (`src/ui/preview_window/window_proc.rs`); polling it would also answer the listing behind.
#[derive(Clone, Copy, Default)]
pub(super) struct NavigationInput {
    pub(super) active: bool,
    pub(super) pressed: bool,
    pub(super) shortcut: bool,
}

/// Virtual keys a typed file name uses: number row `0x30..=0x39`, numpad `0x60..=0x69`, letters
/// `0x41..=0x5a`.
/// Explorer type-ahead moves the selection to the matching item with no navigation key touched;
/// these keys witness that move (`navigation_input`). Codes are keys, not characters
/// (layout-independent: only the fact of keyboard movement matters).
/// GOTCHA: read only when neither Ctrl nor Alt is held; `C` under Ctrl belongs to the text
/// preview's Ctrl+C, which reads its own press bit — whoever reads first consumes it.
pub(super) fn type_ahead_keys() -> impl Iterator<Item = i32> {
    (0x30..=0x39).chain(0x60..=0x69).chain(0x41..=0x5a)
}

/// Navigation keys, type-ahead keys and shortcut keys, read in one pass.
/// WHY one pass: arrows are both navigation keys and half of a shortcut, and `GetAsyncKeyState`'s
/// press bit is consumed by the first read of a key — a second read of the same key in one tick
/// finds the bit already taken (the caller `src/shell/explorer_hook/main_loop.rs` reads
/// navigation ahead of everything else). Arrows are read once; the shortcut asks "is the key
/// down" of that same raw reading.
///
/// Type-ahead keys are read with them though they are not navigation keys: Explorer type-ahead
/// moves the selection (and keyboard item) with no navigation key touched. Without reading them
/// the preview stays on the old item, because focus is only probed briefly after input
/// (`should_probe_keyboard_focus`, `src/shell/explorer_hook/probe_trace.rs`) and typing never
/// reopens that moment. Their fresh press is the same user-chosen navigation and must not be
/// swallowed as a baseline. Read only when neither Ctrl nor Alt is held; command keys stay with
/// their readers (`type_ahead_keys`).
///
/// GOTCHA: `VK_BACK` and `T` are read whatever the modifiers: Backspace navigates with no
/// modifier; `T` typed anywhere sets its own press bit, so gating that read on Ctrl held would
/// leave the bit standing until a later Ctrl press — then read as Ctrl+T opening a tab. Both are
/// read every tick so their bits are consumed.
///
/// A page the user clicked into owns the keyboard (`engine_owns_the_keyboard`,
/// `src/shell/explorer_hook/window_state.rs`): reads are still made (unread bits would linger),
/// but this function returns `NavigationInput::default()` while the page is in front so the folder
/// view sees none of those gestures.
pub(super) fn navigation_input() -> NavigationInput {
    let alt_down = is_key_down(VK_MENU_CODE);
    let ctrl_down = is_key_down(VK_CONTROL_CODE);
    let mut input = NavigationInput::default();

    let navigation_keys = [
        VK_UP, VK_DOWN, VK_LEFT, VK_RIGHT, VK_HOME, VK_END, VK_PRIOR, VK_NEXT,
    ];

    for &key in &navigation_keys {
        let key_vk = key.0 as i32;
        let state = unsafe { GetAsyncKeyState(key_vk) as u16 };

        if is_pressed_or_down_state(state) {
            input.active = true;
        }
        if (state & 0x0001) != 0 {
            input.pressed = true;
        }
        if is_key_down_state(state)
            && is_explorer_navigation_shortcut_key(key_vk, alt_down, ctrl_down)
        {
            input.shortcut = true;
        }
    }

    for key_vk in [VK_BACK_CODE, VK_T_CODE] {
        let state = unsafe { GetAsyncKeyState(key_vk) as u16 };

        if is_pressed_or_down_state(state)
            && is_explorer_navigation_shortcut_key(key_vk, alt_down, ctrl_down)
        {
            input.shortcut = true;
        }
    }

    if !ctrl_down && !alt_down {
        for key_vk in type_ahead_keys() {
            let state = unsafe { GetAsyncKeyState(key_vk) as u16 };

            if is_pressed_or_down_state(state) {
                input.active = true;
            }
            if (state & 0x0001) != 0 {
                input.pressed = true;
            }
        }
    }

    // Reads are done and their press bits spent; a page in front gets the keys, and the folder view
    // sees none of them this tick.
    if engine_owns_the_keyboard() {
        return NavigationInput::default();
    }

    input
}

/// Fallback resync period for a cached keyboard read with no new keyboard edge, milliseconds
/// (`200`). Matches `key_input::A_LATCH_RESYNCS_AFTER_MS` (`src/shell/key_input.rs`).
/// WHY: a remap program between keyboard and desktop can change key state with no hook edge;
/// this bounds how long a cached answer can outlive that change.
pub(super) const KEYBOARD_POLL_RESYNC_MS: u64 = 200;

/// Whether a keyboard poll is due: no previous read, a new keyboard edge (`seq` changed), or the
/// resync quiet elapsed.
fn a_keyboard_poll_is_due(
    last_seq: Option<u64>,
    last_at: Option<Instant>,
    now: Instant,
    seq: u64,
) -> bool {
    match (last_seq, last_at) {
        (Some(last_seq), Some(last_at)) => {
            last_seq != seq
                || now.saturating_duration_since(last_at)
                    >= Duration::from_millis(KEYBOARD_POLL_RESYNC_MS)
        }
        _ => true,
    }
}

/// Result of one `ActiveFocus` keyboard poll: held/active flags plus whether this poll saw fresh
/// edge presses.
#[derive(Clone, Copy, Default)]
pub(super) struct KeyboardPoll {
    pub(super) active: bool,
    pub(super) pressed: bool,
    pub(super) shortcut: bool,
    pub(super) activation_active: bool,
    pub(super) activation_pressed: bool,
}

/// `ActiveFocus` tick keyboard read: navigation + activation keys, polled afresh only when
/// `key_input::keyboard_edge_seq()` (`src/shell/key_input.rs`) moves or
/// `KEYBOARD_POLL_RESYNC_MS` elapses; otherwise reuses last held state with `pressed = false`.
/// CONTRACT: edge-only press bits must never repeat on skipped ticks — held keys keep `active`,
/// `shortcut` and `activation_active` true every tick, while `pressed`/`activation_pressed` are
/// true only on a tick that polled and found a new press. Keeps
/// `keyboard_navigation_press_seq` and `allow_keyboard_preview_on_first_observation` from firing
/// every tick a key is held (`navigation_input`; `src/shell/explorer_hook/main_loop.rs`).
#[derive(Default)]
pub(super) struct KeyboardPollCache {
    seq: Option<u64>,
    at: Option<Instant>,
    active: bool,
    shortcut: bool,
    activation: bool,
}

impl KeyboardPollCache {
    /// Poll through `read` when due; else return cached held state with no press reported.
    pub(super) fn read_or_reuse(
        &mut self,
        now: Instant,
        seq: u64,
        read: impl FnOnce() -> (NavigationInput, (bool, bool)),
    ) -> KeyboardPoll {
        if a_keyboard_poll_is_due(self.seq, self.at, now, seq) {
            let (navigation, (activation_active, activation_pressed)) = read();
            self.seq = Some(seq);
            self.at = Some(now);
            self.active = navigation.active;
            self.shortcut = navigation.shortcut;
            self.activation = activation_active;
            return KeyboardPoll {
                active: navigation.active,
                pressed: navigation.pressed,
                shortcut: navigation.shortcut,
                activation_active,
                activation_pressed,
            };
        }

        KeyboardPoll {
            active: self.active,
            pressed: false,
            shortcut: self.shortcut,
            activation_active: self.activation,
            activation_pressed: false,
        }
    }

    /// Clear the cache so the next tick reads afresh: drains spend standing press bits outside this
    /// cache and the leftover held booleans must not be reused
    /// (`src/shell/explorer_hook/main_loop.rs`).
    pub(super) fn invalidate(&mut self) {
        self.seq = None;
        self.at = None;
        self.active = false;
        self.shortcut = false;
        self.activation = false;
    }
}

pub(super) fn mouse_navigation_buttons(
) -> [windows::Win32::UI::Input::KeyboardAndMouse::VIRTUAL_KEY; 2] {
    [VK_XBUTTON1, VK_XBUTTON2]
}

pub(super) fn is_mouse_navigation_button_detected() -> bool {
    mouse_navigation_buttons()
        .iter()
        .any(|&key| unsafe { is_pressed_or_down_state(GetAsyncKeyState(key.0 as i32) as u16) })
}

/// The three press buttons, left first: `[VK_LBUTTON, VK_RBUTTON, VK_MBUTTON]`.
/// CONTRACT: order is part of `mouse_buttons` — index 0 identifies the left button.
pub(super) fn mouse_press_buttons() -> [windows::Win32::UI::Input::KeyboardAndMouse::VIRTUAL_KEY; 3]
{
    [VK_LBUTTON, VK_RBUTTON, VK_MBUTTON]
}

/// Whether a press of `vk` picks in a listing: one of left/right/middle, excluding whichever
/// buttons the pin key's bound chords name (`pin_mouse_buttons`; zero entries for unbound slots;
/// empty list means all three pick; see `mouse_buttons` and
/// `key_input::a_mouse_button_is_the_pin_key`, `src/shell/key_input.rs`).
/// INVARIANT: the pin key's own mouse button is the pin key, never a listing click. The press
/// that raised a pin can still be set in polled press bits on the first pinned tick after
/// `PIN_UP`; reading it as a click sends the pick/no-pick road — pin lowered behind the listing
/// or arrival hold cut to a pick's grace (`FocusMoveInput.clicked`,
/// `PreviewMessage::PinPress`/`PinNoPick`). The mouse-hook click event already excludes a
/// pin-key button.
pub(super) fn a_press_is_a_pick_button(
    vk: windows::Win32::UI::Input::KeyboardAndMouse::VIRTUAL_KEY,
    pin_mouse_buttons: &[i32],
) -> bool {
    (vk == VK_LBUTTON || vk == VK_RBUTTON || vk == VK_MBUTTON)
        && !pin_mouse_buttons.contains(&(vk.0 as i32))
}

/// What moved the focus on one tick, as `PinUpdateWatch::focus_moved_by_key`
/// (`src/shell/explorer_hook/pin_watch.rs`) reads it (built by `focus_move_keyboard_input`).
///
/// Only a user-walked key lands focus on a file the user picked: an arrow, Home, End, page key,
/// or letter/digit (Explorer type-ahead) *walks* the selection. Everything else puts focus on an
/// item nobody chose: Enter (opens folder/document); Explorer shortcuts (Backspace, Alt+arrow,
/// Ctrl+T); Tab (moves among view elements; Ctrl+Tab switches Explorer tabs); a click (pointer on
/// the view: tab, breadcrumb, tree folder, file); mouse side buttons; Delete (removes focused
/// item, focuses successor); any key with Ctrl, Alt or Win held (a command, not a move — Ctrl+Tab,
/// Ctrl+1, Ctrl+L, Alt+Tab change listing/view and never walk a selection).
#[derive(Clone, Copy, Default)]
pub(super) struct FocusMoveInput {
    /// A key walking the listing was pressed or is held.
    pub(super) walked_by_key: bool,
    /// Something moved focus without a walking key.
    pub(super) moved_otherwise: bool,
    /// The pointer acted on the view (a click). Read from the mouse-hook click event
    /// (`app::seam::click_ticket`), not polled press bits: a click before pin open is not this pin's,
    /// and a click followed by fast scroll keeps its own point (`app::seam::click_point`). A
    /// pin-key-bound mouse button is never a click here.
    pub(super) clicked: bool,
}

/// Always-run mouse half of a pinned tick (`src/shell/explorer_hook/main_loop.rs`): reads the
/// three buttons fresh every tick and publishes left down/pressed for the pin's own press
/// handling (see `MouseButtons`, `publish_pin_media_press`). `MouseButtons::picked` is discarded
/// here; a pinned tick's `FocusMoveInput.clicked` comes from the mouse-hook event
/// (`app::seam::click_ticket`).
pub(super) fn pinned_mouse_buttons() -> MouseButtons {
    let mouse = mouse_buttons();

    // Publish left state for the pin's press handling instead of re-reading there: that code runs on
    // the preview thread, and a second read of the key would spend the press this pass found
    // (`MouseButtons`; `settle_pinned_engine_press`, `src/ui/preview_window/pin_drag.rs`).
    publish_pin_media_press(mouse.left_down, mouse.left_pressed);

    mouse
}

/// Keyboard + modifier half of a pinned tick's `FocusMoveInput`, polled fresh when due: what
/// walks the listing and what moves focus otherwise (`FocusMoveInput`). Mouse navigation buttons
/// are read separately every following tick; mouse buttons come from `pinned_mouse_buttons`.
pub(super) fn focus_move_keyboard_input() -> (bool, bool) {
    let navigation = navigation_input();
    let (_, activation_pressed) = activation_key_input_state();
    let (_, deletion_pressed) = key_input_state(&[VK_DELETE]);
    // Tab does not walk the listing: it moves among the view's own elements; Ctrl+Tab switches
    // Explorer tabs — the only move to another listing neither the shortcut set nor mouse side
    // buttons answer (`is_explorer_navigation_shortcut_key`).
    let (_, tab_pressed) = key_input_state(&[VK_TAB]);

    (
        navigation.active,
        navigation.shortcut
            || activation_pressed
            || deletion_pressed
            || tab_pressed
            || is_key_down(VK_CONTROL_CODE)
            || is_key_down(VK_MENU_CODE)
            || is_key_down(VK_LWIN_CODE)
            || is_key_down(VK_RWIN_CODE),
    )
}

/// Spend press bits of every key the pinned focus-move poll reads plus mouse navigation buttons,
/// without acting on them. Called once when the poll resumes after being skipped (`Update
/// Preview` off -> on, or a pin closed): keys pressed while nothing read would otherwise report a
/// fresh press on the next poll.
pub(super) fn drain_focus_move_press_bits() {
    let _ = navigation_input();
    let _ = activation_key_input_state();
    let _ = key_input_state(&[VK_DELETE]);
    let _ = key_input_state(&[VK_TAB]);
    let _ = is_mouse_navigation_button_detected();
    let _ = is_key_down(VK_CONTROL_CODE);
    let _ = is_key_down(VK_MENU_CODE);
    let _ = is_key_down(VK_LWIN_CODE);
    let _ = is_key_down(VK_RWIN_CODE);
}

/// Keyboard half of a pinned tick's `FocusMoveInput`, gated by the same keyboard edge +
/// `KEYBOARD_POLL_RESYNC_MS` (200 ms) resync as `KeyboardPollCache`. Both booleans are held
/// state, so a skipped tick repeats the last poll's `walked_by_key`/`moved_otherwise`: a held
/// walking key keeps reporting a walk every tick, and a held modifier keeps counting as a move
/// by other means (see
/// `src/shell/explorer_hook/tests/picks.rs::a_focus_moved_by_anything_but_a_key_walking_is_not_a_pick`).
/// `clicked` and mouse navigation buttons are read fresh outside this cache.
#[derive(Default)]
pub(super) struct FocusMovePollCache {
    seq: Option<u64>,
    at: Option<Instant>,
    walked_by_key: bool,
    moved_otherwise: bool,
}

impl FocusMovePollCache {
    /// Poll through `read` when due; else return the cached held booleans.
    pub(super) fn read_or_reuse(
        &mut self,
        now: Instant,
        seq: u64,
        read: impl FnOnce() -> (bool, bool),
    ) -> (bool, bool) {
        if a_keyboard_poll_is_due(self.seq, self.at, now, seq) {
            let (walked_by_key, moved_otherwise) = read();
            self.seq = Some(seq);
            self.at = Some(now);
            self.walked_by_key = walked_by_key;
            self.moved_otherwise = moved_otherwise;
            return (walked_by_key, moved_otherwise);
        }

        (self.walked_by_key, self.moved_otherwise)
    }

    /// Clear the cache so the next tick reads the keyboard afresh.
    pub(super) fn invalidate(&mut self) {
        self.seq = None;
        self.at = None;
        self.walked_by_key = false;
        self.moved_otherwise = false;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn navigation(active: bool, pressed: bool, shortcut: bool) -> NavigationInput {
        NavigationInput {
            active,
            pressed,
            shortcut,
        }
    }

    #[test]
    fn a_keyboard_poll_reuses_held_state_and_reports_no_press_on_a_skipped_tick() {
        let started = Instant::now();
        let mut cache = KeyboardPollCache::default();
        let calls = std::cell::Cell::new(0);

        let first = cache.read_or_reuse(started, 7, || {
            calls.set(calls.get() + 1);
            (navigation(true, true, true), (true, true))
        });
        assert_eq!(
            calls.get(),
            1,
            "the first tick has no cached answer to reuse"
        );
        assert!(first.active && first.pressed && first.shortcut);
        assert!(first.activation_active && first.activation_pressed);

        let skipped = cache.read_or_reuse(started + Duration::from_millis(50), 7, || {
            calls.set(calls.get() + 1);
            (navigation(false, false, false), (false, false))
        });
        assert_eq!(
            calls.get(),
            1,
            "no edge and inside the resync interval: reuse"
        );
        assert!(skipped.active, "a held key keeps reporting active");
        assert!(
            skipped.shortcut,
            "and a held shortcut keeps reporting shortcut"
        );
        assert!(skipped.activation_active, "and held activation stays held");
        assert!(
            !skipped.pressed && !skipped.activation_pressed,
            "a skipped tick reports no edge press"
        );
    }

    #[test]
    fn a_keyboard_poll_reads_again_on_an_edge_or_after_the_resync_interval() {
        let started = Instant::now();
        let mut cache = KeyboardPollCache::default();
        let calls = std::cell::Cell::new(0);

        cache.read_or_reuse(started, 3, || {
            calls.set(calls.get() + 1);
            (navigation(true, false, false), (false, false))
        });
        let on_edge = cache.read_or_reuse(started, 4, || {
            calls.set(calls.get() + 1);
            (navigation(false, true, false), (true, true))
        });
        assert_eq!(
            calls.get(),
            2,
            "a new keyboard edge reads the keyboard again"
        );
        assert!(!on_edge.active && on_edge.pressed);
        assert!(on_edge.activation_active && on_edge.activation_pressed);

        let on_resync = cache.read_or_reuse(
            started + Duration::from_millis(KEYBOARD_POLL_RESYNC_MS),
            4,
            || {
                calls.set(calls.get() + 1);
                (navigation(false, false, false), (false, false))
            },
        );
        assert_eq!(calls.get(), 3, "the 200 ms resync reads with no edge");
        assert!(!on_resync.active && !on_resync.pressed);
    }

    #[test]
    fn invalidating_a_keyboard_poll_forces_the_next_tick_to_read_again() {
        let started = Instant::now();
        let mut cache = KeyboardPollCache::default();
        let calls = std::cell::Cell::new(0);

        cache.read_or_reuse(started, 9, || {
            calls.set(calls.get() + 1);
            (navigation(true, true, false), (true, true))
        });
        assert_eq!(calls.get(), 1);

        cache.invalidate();
        let after_drain = cache.read_or_reuse(started, 9, || {
            calls.set(calls.get() + 1);
            (navigation(false, false, false), (false, false))
        });
        assert_eq!(
            calls.get(),
            2,
            "invalidation after a drain must not reuse the stale held booleans"
        );
        assert!(!after_drain.active && !after_drain.pressed);
        assert!(!after_drain.activation_active && !after_drain.activation_pressed);
    }

    #[test]
    fn a_focus_move_poll_keeps_held_booleans_across_skipped_ticks() {
        let started = Instant::now();
        let mut cache = FocusMovePollCache::default();
        let calls = std::cell::Cell::new(0);

        let first = cache.read_or_reuse(started, 2, || {
            calls.set(calls.get() + 1);
            (true, true)
        });
        assert_eq!(first, (true, true));
        assert_eq!(calls.get(), 1);

        let held = cache.read_or_reuse(started + Duration::from_millis(30), 2, || {
            calls.set(calls.get() + 1);
            (false, false)
        });
        assert_eq!(
            calls.get(),
            1,
            "a held key and modifier stay held between edges"
        );
        assert_eq!(
            held,
            (true, true),
            "held walking and modified keys keep their booleans every tick"
        );

        let released = cache.read_or_reuse(started + Duration::from_millis(40), 3, || {
            calls.set(calls.get() + 1);
            (false, false)
        });
        assert_eq!(calls.get(), 2, "the release edge reads the keyboard again");
        assert_eq!(released, (false, false));

        cache.invalidate();
        let after_reset = cache.read_or_reuse(started + Duration::from_millis(45), 3, || {
            calls.set(calls.get() + 1);
            (true, false)
        });
        assert_eq!(calls.get(), 3, "invalidation forces a fresh read");
        assert_eq!(after_reset, (true, false));

        let on_resync = cache.read_or_reuse(
            started + Duration::from_millis(45 + KEYBOARD_POLL_RESYNC_MS),
            3,
            || {
                calls.set(calls.get() + 1);
                (false, false)
            },
        );
        assert_eq!(calls.get(), 4, "the 200 ms resync reads with no edge");
        assert_eq!(on_resync, (false, false));
    }
}
