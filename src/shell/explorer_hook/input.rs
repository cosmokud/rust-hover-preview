//! What the keyboard and the mouse are doing, read once per tick and handed to whatever
//! asks: the three buttons, the keys that matter, and the navigation a tick is allowed
//! to treat as movement in the listing.
//!
//! One reader per key on purpose. A press bit is spent by the first read of it, so two
//! readers on two threads are one answer and one silence, and which of them is which is
//! a race.

use super::*;

/// Left, right and middle buttons as one pass over them finds them.
///
/// They are deliberate input even when the cursor never moves: the folder a double-click
/// opens is user navigation, not a background change the preview has to wait out.
///
/// The left button is kept apart from the other two, and the pass is the only read of them
/// in the app, because a press bit is spent by the first read of a key: two readers on two
/// threads are one answer and one silence, and which of them it is is a race. The pin's own
/// press handling needs the left button on its own — a drag is begun from a press, and a
/// right button is not one — and it is asked from the preview thread, which therefore reads
/// what this pass published rather than reading the key again (see `publish_pin_media_press`
/// and `settle_pinned_engine_press`).
#[derive(Clone, Copy, Default)]
pub(super) struct MouseButtons {
    /// Whether any of the three is down, which is what the hold a page is dragged under and
    /// the settle a press ends are both read of.
    pub(super) active: bool,
    /// Whether any of them was pressed since the previous pass: the transition, which is
    /// what a folder change is told apart from a held key by.
    pub(super) pressed: bool,
    /// Whether a press button that picks in a listing — not one the pin key is bound to — was
    /// pressed since the previous pass (see `a_press_is_a_pick_button`).
    ///
    /// This is the polled press bit, which is never drained while previews are held back: a
    /// pinned tick's click witness comes from the mouse hook's event instead (see
    /// `app::seam::click_ticket`), and the first pinned tick discards this bit.
    pub(super) picked: bool,
    /// Whether the left button is down on its own.
    left_down: bool,
    /// Whether the left button was pressed since the previous pass on its own.
    left_pressed: bool,
}

/// The left button as the previous pass found it: nothing read yet, up, or down.
const NOT_READ: u8 = 0;
const UP: u8 = 1;
const DOWN: u8 = 2;

static LEFT_BUTTON: AtomicU8 = AtomicU8::new(NOT_READ);

/// Read the buttons, and keep the left one apart as above. The index rather than the key is
/// what tells the left button from the other two, which is why `mouse_press_buttons` leads
/// with it and why that order is part of this function's contract.
pub(super) fn mouse_buttons() -> MouseButtons {
    let mut state = MouseButtons::default();
    // **The pin key's own mouse button is the pin key and not a pick click.** The press bit of
    // a mouse button is read only on a pinned tick, so the middle press that took a pin up is
    // still standing on the first pinned tick; the click event itself already excludes a button
    // the pin key is bound to (see `a_press_is_a_pick_button`).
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
            // The press the system's own bit did not keep: that bit is not there on every press —
            // the tick after a click made in Explorer, the listing a pin follows, has been seen
            // without it — and the first press after the pin was clicked is exactly the one a
            // demote waits on. The button's down state is there on every tick, so a press is also
            // the tick the button comes up on.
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

/// How close together two presses have to be in time for the machine to call them one gesture.
///
/// The system's own answer rather than a number chosen here, and read from the mouse settings
/// rather than written down because it is the very window Explorer reads the double-click that
/// opens a folder in. A rule wider than it would answer a pick to a press the shell has already
/// said is part of a gesture; one narrower would answer a gesture's second press as a pick of its
/// own (see `PinUpdateWatch::press_is_a_pick`).
pub(super) fn double_click_ms() -> u64 {
    u64::from(unsafe { GetDoubleClickTime() })
}

/// Enter opens the focused item, so it drives folder changes without any
/// pointer input at all.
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

/// Everything one poll of the keyboard says about navigation.
///
/// `active` is true while a navigation key — or one of the keys a file name is typed
/// with, which is what Explorer's own type-ahead answers — is held or was pressed since
/// the previous poll, and `pressed` is the fresh press transition alone: a held key keeps
/// reporting `active` forever, so a folder change uses `pressed` to tell a new key press
/// apart from state left over from the navigation that opened the folder (see
/// `keyboard_navigation_press_seq`).
///
/// `shortcut` is Explorer's own navigation being *asked* for — a Backspace, an arrow under
/// Alt, a Ctrl+T — which is input the app acts on rather than state it waits out.
///
/// There is no arrow here that walks a pinned window. An arrow a pin answers is a key Windows
/// routed to the pin because the pin is the window the user is in, so it arrives as a message
/// and is answered in the pin's own window procedure (see `pinned_key_command`). Reading the
/// arrow from the keyboard instead would be reading a key nobody sent this app, and would
/// answer it in addition to the listing behind, which is where a folder listing moved while a
/// preview nobody was in had come to.
#[derive(Clone, Copy, Default)]
pub(super) struct NavigationInput {
    pub(super) active: bool,
    pub(super) pressed: bool,
    pub(super) shortcut: bool,
}

/// The keys a file name is typed with: the letters and the digits, the numpad's own among
/// them. Explorer answers a name being typed with its type-ahead, which moves the selection
/// to the item the name matches — an item the keyboard is on changing with no navigation key
/// touched — and these are the keys that say it is happening (see `navigation_input`).
///
/// The codes are the keys rather than the characters, so a name typed on a layout that is
/// not this one is read as the same keys: what has to be noticed is that the keyboard has
/// moved the item, and not what the name spells. They are read only where neither Ctrl nor
/// Alt is held — a letter under one of those is a command, and a command is not a name —
/// which is what keeps the press bit of `C` where it belongs: the text preview's own Ctrl+C
/// reads that key for itself, and a press bit is consumed by whoever reads it first.
pub(super) fn type_ahead_keys() -> impl Iterator<Item = i32> {
    (0x30..=0x39).chain(0x60..=0x69).chain(0x41..=0x5a)
}

/// The navigation keys, the keys a file name is typed with, and the shortcuts made of
/// them, read in one pass.
///
/// One pass because the keys overlap: the arrows are navigation keys *and* half of a
/// shortcut, and the press bit `GetAsyncKeyState` reports is consumed by whoever reads a key
/// first — so a second read of the same key in one tick is not the same answer twice, it is
/// a read that finds the bit already taken (see the caller, which reads the navigation keys
/// ahead of everything else for exactly that reason). The arrows are read here, once, and
/// the shortcut asks its question of the same reading: whether the key is *down*, which is
/// what the second read would have found.
///
/// The keys a name is typed with are read with them, and they are not navigation keys at
/// all: Explorer answers a name being typed with its own type-ahead, which moves the
/// selection — and with it the item the keyboard is on — with none of the keys above
/// touched. A preview that did not read them would stay on the item the keyboard came from,
/// because the focus is only probed for a moment after input
/// (`should_probe_keyboard_focus`) and typing would never open that moment again. They open
/// it as a navigation key does, and their fresh press is the same fresh press: what the
/// typing selected is the user's own choice and must not be swallowed as a baseline. They
/// are read only where neither Ctrl nor Alt is held, so a command is not read as a name and
/// the keys a command is made of are left to whoever reads them (see `type_ahead_keys`).
///
/// The two keys that make a shortcut and are not navigation keys are read whatever the
/// modifiers are, and that is not an oversight. A Backspace navigates with no modifier at
/// all, so gating it on a modifier would lose the shortcut outright; and a `T` typed
/// anywhere on the machine sets its own press bit, so gating *that* read on Ctrl being held
/// would leave the bit standing until Ctrl was next pressed — and a Ctrl pressed for
/// something else would then read as a Ctrl+T that opens a tab. What leaving a press bit
/// standing costs is the read that consumes it, which is why both are read every tick.
///
/// A page the user has clicked into owns the keyboard, and everything read above belongs to
/// the page: Explorer's navigation shortcut — an arrow under a modifier, a Backspace, a `T`
/// — and Explorer's type-ahead, a letter or a digit, are gestures the user made on the page
/// and not in the folder view. The reads are still made — that is the point of them, and a
/// key not read here is a press bit left standing to be read later as somebody else's
/// gesture — but nothing this function has worked out is acted on while the page is in front
/// (see `engine_owns_the_keyboard`).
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

    // The pass is over and the press bits it found are spent, so there is nothing left to
    // hand back: the page in front gets the keys, and the folder view is not told about any
    // of them this tick.
    if engine_owns_the_keyboard() {
        return NavigationInput::default();
    }

    input
}

/// How long a cached keyboard read may be reused with no new keyboard edge before the
/// fallback poll runs again, matching `key_input::A_LATCH_RESYNCS_AFTER_MS`. A remap
/// program between the keyboard and the desktop can change key state with no hook edge to
/// announce it, so this bounds how long a cached answer can outlive that change.
pub(super) const KEYBOARD_POLL_RESYNC_MS: u64 = 200;

/// Whether a cached keyboard read must be replaced by a fresh poll: no read yet, a new
/// keyboard edge since the last one, or the fallback resync quiet elapsed.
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

/// The held half of one `ActiveFocus` keyboard poll, and whether this poll saw an edge press.
#[derive(Clone, Copy, Default)]
pub(super) struct KeyboardPoll {
    pub(super) active: bool,
    pub(super) pressed: bool,
    pub(super) shortcut: bool,
    pub(super) activation_active: bool,
    pub(super) activation_pressed: bool,
}

/// The `ActiveFocus` tick's keyboard read: navigation keys plus the activation key, polled
/// afresh only when `key_input::keyboard_edge_seq()` has moved or `KEYBOARD_POLL_RESYNC_MS`
/// has elapsed since the last poll, and otherwise answered from the last held state with
/// `pressed = false`.
///
/// The edge-only press bits are what a skipped tick must not repeat: a held key keeps
/// reporting `active` (and `shortcut` / `activation_active`) on every tick, while `pressed`
/// is true only on the tick that actually polled and found a new press. That is what keeps
/// `keyboard_navigation_press_seq` and `allow_keyboard_preview_on_first_observation` from
/// firing on every tick a key is held (see `navigation_input` and `main_loop`).
#[derive(Default)]
pub(super) struct KeyboardPollCache {
    seq: Option<u64>,
    at: Option<Instant>,
    active: bool,
    shortcut: bool,
    activation: bool,
}

impl KeyboardPollCache {
    /// Poll the keyboard through `read` when due, or return the held state cached by the
    /// last poll with no press reported.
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

    /// Forget the last poll so the next tick reads the keyboard afresh: the folder-change
    /// drain spends the standing press bits outside this cache, and the held booleans it
    /// leaves behind are not to be trusted (see `main_loop`).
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

/// The three press buttons, left one first.
///
/// The order is part of `mouse_buttons`' contract rather than a list: the left button is the
/// one the pin's own press handling is asked about on its own, and the index is what tells
/// it from the other two.
pub(super) fn mouse_press_buttons() -> [windows::Win32::UI::Input::KeyboardAndMouse::VIRTUAL_KEY; 3]
{
    [VK_LBUTTON, VK_RBUTTON, VK_MBUTTON]
}

/// Whether a press of `vk` is a press that picks in a listing: one of the press buttons, and
/// never a mouse button the pin key is bound to.
///
/// **The pin key's own mouse button is the key, not a click on the listing.** The hook reads the
/// button press bits only on a pinned tick, so the middle press that took a pin up is still
/// standing on the first pinned tick after `PIN_UP` — and read as a click it sends the pick/no-pick
/// road after the very press that raised the pin: the pin is lowered behind the listing, or the
/// arrival hold's long clock is cut to a pick's grace (see `FocusMoveInput.clicked`,
/// `PreviewMessage::PinPress` and `PreviewMessage::PinNoPick`).
///
/// `pin_mouse_buttons` is the press buttons the pin key is bound to right now, as virtual keys
/// with zero for a button nothing binds (see `mouse_buttons` and
/// `key_input::a_mouse_button_is_the_pin_key`). An empty list leaves every press button a pick
/// button, exactly as before.
pub(super) fn a_press_is_a_pick_button(
    vk: windows::Win32::UI::Input::KeyboardAndMouse::VIRTUAL_KEY,
    pin_mouse_buttons: &[i32],
) -> bool {
    (vk == VK_LBUTTON || vk == VK_RBUTTON || vk == VK_MBUTTON)
        && !pin_mouse_buttons.contains(&(vk.0 as i32))
}

/// Which of the two things that move the focus did so on one tick, as the rule that tells a pin's
/// keyboard pick from a listing that changed under it reads them (see `focus_move_keyboard_input`
/// and `PinUpdateWatch::focus_moved_by_key`).
///
/// Two things move the focus in Explorer, and only one of them lands it on a file the user picked.
/// A key the user presses — an arrow, Home, End, a page key, or a letter or a digit, which Explorer
/// answers with its own type-ahead — *walks* the selection, and what it comes to rest on is the
/// user's own choice. Everything else puts the focus on an item that nobody chose: an Enter, which
/// opens the folder or the document the focus was on; a shortcut of Explorer's own, which is a
/// Backspace, an arrow under Alt, or a Ctrl+T; a Tab, which moves between the view's own elements
/// and switches Explorer's own tabs under Ctrl; a click, which is the pointer acting on the view —
/// a tab, a breadcrumb, a folder in the tree, or a file; the mouse's own navigation buttons; a
/// Delete, which takes what the focus was on out of the listing and lands the focus on whatever
/// takes its place; and any key held with Ctrl, Alt or Windows down, which is a command rather than
/// a move (a Ctrl+Tab, a Ctrl+1, a Ctrl+L and an Alt+Tab all change which listing is on screen or
/// what it is showing, and none of them walks a selection).
#[derive(Clone, Copy, Default)]
pub(super) struct FocusMoveInput {
    /// A key that walks a listing was pressed or is held.
    pub(super) walked_by_key: bool,
    /// Something that moves the focus without a key having walked it did so.
    pub(super) moved_otherwise: bool,
    /// The pointer acted on the view, which is a click. It is read from the mouse hook's click
    /// event rather than from the polled press bits, so a click made before the pin opened is not
    /// one of this pin's and a click followed by a fast scroll keeps its own point (see
    /// `app::seam::click_ticket` and `app::seam::click_point`). A mouse button the pin key is
    /// bound to is not a click here.
    pub(super) clicked: bool,
}

/// The always-run mouse half of a pinned tick's input: the three mouse buttons read fresh every
/// tick, the left button kept apart within the pass and published for the pin's own press handling
/// (see `MouseButtons` and `publish_pin_media_press`). `MouseButtons::picked` is discarded: a
/// pinned tick's `FocusMoveInput.clicked` comes from the mouse hook's click event (see
/// `app::seam::click_ticket`).
pub(super) fn pinned_mouse_buttons() -> MouseButtons {
    let mouse = mouse_buttons();

    // What the pin's own press handling needs, published rather than read again there — it
    // runs on the preview thread, and a read of the key from that thread would spend the
    // press this pass has just found, which is the very click the listing behind the pin is
    // answered by (see `MouseButtons` and `settle_pinned_engine_press`).
    publish_pin_media_press(mouse.left_down, mouse.left_pressed);

    mouse
}

/// The keyboard and modifier half of a pinned tick's `FocusMoveInput`, read fresh: what walks the
/// listing, and what moves the focus by other means (see `FocusMoveInput`). The mouse navigation
/// buttons are read separately and fresh on every tick the pin is following, and the mouse buttons
/// themselves are `pinned_mouse_buttons`.
pub(super) fn focus_move_keyboard_input() -> (bool, bool) {
    let navigation = navigation_input();
    let (_, activation_pressed) = activation_key_input_state();
    let (_, deletion_pressed) = key_input_state(&[VK_DELETE]);
    // A Tab is not a key that walks a listing: it moves between the view's own elements, and a Tab
    // under Ctrl is a tab of Explorer's switched — the one move onto another listing that neither
    // the shortcut set nor a button of the mouse's answers (see `is_explorer_navigation_shortcut_key`).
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

/// Spend the press bits of every key the pinned focus-move poll reads, and of the mouse's
/// navigation buttons, without acting on them. Called once when the poll resumes after being
/// skipped (`Update Preview` off to on, or a pin closed): a key pressed while nothing was reading
/// would otherwise leave a standing press bit that the next poll reported as a fresh press.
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

/// The pinned tick's keyboard half of `FocusMoveInput`, gated on the same keyboard edge + 200 ms
/// resync as `KeyboardPollCache`. Both answers are held state, so a skipped tick reports the same
/// `walked_by_key` / `moved_otherwise` booleans the last poll did: a held walking key keeps
/// reporting a walk on every tick, and a held modifier keeps counting as a move by other means
/// (see `picks.rs`). `clicked` and the mouse navigation buttons are read fresh outside this cache.
#[derive(Default)]
pub(super) struct FocusMovePollCache {
    seq: Option<u64>,
    at: Option<Instant>,
    walked_by_key: bool,
    moved_otherwise: bool,
}

impl FocusMovePollCache {
    /// Poll the keyboard half through `read` when due, or return the held booleans cached by
    /// the last poll.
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

    /// Forget the last poll so the next tick reads the keyboard afresh.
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
