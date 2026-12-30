//! Key-binding syntax: comma-separated alternatives, `+`-joined chord keys, main key last.
//!
//! `config.ini` and tray settings spell a binding as alternatives separated by `,` and the keys
//! of one alternative separated by `+` (`space,page_down`, `ctrl+alt+space`, `ctrl+mouse4`).
//! CONTRACT: the last token of an alternative is its main key (the press edge the hook counts);
//! earlier tokens only have to be held. A single key is the one-token case.
//!
//! Mouse buttons `mouse3`, `mouse4`, `mouse5` map to `VK_MBUTTON` (0x04), `VK_XBUTTON1` (0x05),
//! `VK_XBUTTON2` (0x06), so one `GetAsyncKeyState` down-state read covers keys and mouse buttons.
//! Left/right buttons (`mouse1`/`mouse2`) are not names this module takes.

use windows::Win32::UI::Input::KeyboardAndMouse::GetAsyncKeyState;

use super::key_input::key_to_vk;

/// Fallback pin key binding (empty or unparseable `pin_key` setting): middle mouse button or
/// Space.
pub(crate) const DEFAULT_PIN_KEY: &str = "mouse3,space";

/// Fallback trigger key binding (empty or unparseable `trigger_key` setting): `alt`.
pub(crate) const DEFAULT_TRIGGER_KEY: &str = "alt";

/// Maximum alternatives a binding may name; also the length of the packed chord tables the hook
/// reads (`key_input::PIN_CHORDS`, `TOGGLE_CHORDS`, `TRIGGER_CHORDS`).
pub(crate) const MAX_ALTERNATIVES: usize = 8;

/// Maximum keys one alternative may name, main key included (so at most 5 companions).
pub(crate) const MAX_CHORD_KEYS: usize = 6;

/// One alternative: the keys in the order they were written, the main key last.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Alternative {
    keys: Vec<i32>,
}

impl Alternative {
    /// The key whose press is the edge this alternative is counted on.
    fn main(&self) -> i32 {
        *self.keys.last().expect("a parsed alternative has a key")
    }

    /// The keys that only have to be held for it.
    fn companions(&self) -> &[i32] {
        &self.keys[..self.keys.len() - 1]
    }
}

/// A whole setting: one or more alternatives, any of which is the binding.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Binding {
    alternatives: Vec<Alternative>,
}

/// Resolve one token (trimmed, ASCII-lowercased) to a Windows virtual key: `mouse3`/`mouse4`/
/// `mouse5` -> 0x04/0x05/0x06; everything else delegates to `key_input::key_to_vk`.
pub(crate) fn parse_key(token: &str) -> Option<i32> {
    let token = token.trim().to_ascii_lowercase();
    match token.as_str() {
        "mouse3" => Some(0x04), // VK_MBUTTON
        "mouse4" => Some(0x05), // VK_XBUTTON1
        "mouse5" => Some(0x06), // VK_XBUTTON2
        _ => key_to_vk(&token),
    }
}

/// Parse a binding string, or `None` if any token is not a key, any alternative names more than
/// `MAX_CHORD_KEYS` keys, or there are more than `MAX_ALTERNATIVES` alternatives.
pub(crate) fn parse_binding(s: &str) -> Option<Binding> {
    let mut alternatives = Vec::new();
    for alternative in s.split(',') {
        let keys = alternative
            .split('+')
            .map(parse_key)
            .collect::<Option<Vec<_>>>()?;
        if keys.is_empty() || keys.len() > MAX_CHORD_KEYS {
            return None;
        }
        alternatives.push(Alternative { keys });
    }
    if alternatives.len() > MAX_ALTERNATIVES {
        return None;
    }
    Some(Binding { alternatives })
}

/// Parse `s`, falling back to `default` when `s` is empty or unparseable.
/// CONTRACT: `default` must itself parse (panics via `expect` otherwise); built-ins do.
pub(crate) fn parse_or_default(s: &str, default: &str) -> Binding {
    parse_binding(s)
        .or_else(|| parse_binding(default))
        .expect("the built-in default is a key name")
}

/// `parse_or_default`, plus one stderr line when a non-empty `s` was rejected and `default` used:
/// `config.ini: <what> "<s>" is not a key name this build reads; using "<default>"`.
///
/// WHY: a rejected spelling is a setting the user meant that the app would otherwise ignore
/// silently. Emitted once per resolution — callers resolve on startup, config reload, or tray
/// toggle (`shell::key_input::refresh`), not per tick — on the same `config.ini:` stderr channel
/// the config loader uses (`src/config/config/settings_io.rs`).
pub(crate) fn parse_or_default_saying(s: &str, default: &str, what: &str) -> Binding {
    match parse_binding(s) {
        Some(binding) => binding,
        None => {
            // Empty setting = file said nothing -> fall back silently; a non-empty unreadable
            // spelling is the one worth reporting.
            if !s.trim().is_empty() {
                eprintln!(
                    "config.ini: {what} \"{s}\" is not a key name this build reads; using \"{default}\""
                );
            }
            parse_binding(default).expect("the built-in default is a key name")
        }
    }
}

/// Whether every key of any alternative is held (`is_down`). Test-only now: the trigger key's
/// poll goes through `key_input::trigger_is_held` (hook latch OR `packed_companions_held_with`
/// over packed chords); kept as the executable statement of the rule.
#[cfg(test)]
pub(crate) fn binding_is_active_with(b: &Binding, is_down: impl Fn(i32) -> bool) -> bool {
    b.alternatives
        .iter()
        .any(|alternative| alternative.keys.iter().all(|&vk| is_down(vk)))
}

/// Whether `vk` is an alternative's main key with all its companions held (`is_down`). A key
/// listed both as companion and main (e.g. `ctrl+ctrl`) is still the last token's main key; the
/// main key's own held state is checked by the caller (`binding_press_matches`,
/// `packed_press_matches`).
#[cfg(test)]
pub(crate) fn press_matches_with(b: &Binding, vk: i32, is_down: impl Fn(i32) -> bool) -> bool {
    b.alternatives.iter().any(|alternative| {
        alternative.main() == vk && alternative.companions().iter().all(|&key| is_down(key))
    })
}

/// Whether a keyboard press of `vk` is the press edge of any alternative: `vk` is a main key
/// and its companions are held now (`key_is_down`). Test-only.
#[cfg(test)]
pub(crate) fn binding_press_matches(b: &Binding, vk: i32) -> bool {
    press_matches_with(b, vk, key_is_down)
}

/// Pack an alternative into one `u64` the low-level hook can read without a lock.
/// LAYOUT: bits 0..8 main key; bits 8..12 companion count (4 bits, read masked `& 0xF`); bits
/// 12.. one byte per companion in written order (`12 + index * 8`). Keys are masked to 0xFF;
/// 0 marks an unused slot (`packed_press_matches`/`packed_held` reject it).
pub(crate) fn packed_chord(alternative: &Alternative) -> u64 {
    let mut packed = alternative.main() as u64 & 0xFF;
    packed |= (alternative.companions().len() as u64) << 8;
    for (index, &vk) in alternative.companions().iter().enumerate() {
        packed |= (vk as u64 & 0xFF) << (12 + index * 8);
    }
    packed
}

/// Pack every alternative of `b` into a fixed `[u64; MAX_ALTERNATIVES]` table; unused slots are 0.
/// CONTRACT: `parse_binding` rejects more than `MAX_ALTERNATIVES` alternatives, so no slot is
/// dropped.
pub(crate) fn packed_binding(b: &Binding) -> [u64; MAX_ALTERNATIVES] {
    let mut slots = [0; MAX_ALTERNATIVES];
    for (slot, alternative) in slots.iter_mut().zip(&b.alternatives) {
        *slot = packed_chord(alternative);
    }
    slots
}

/// Main-key byte of `packed` (`packed & 0xFF`); 0 for an unused slot.
pub(crate) fn packed_main(packed: u64) -> i32 {
    (packed & 0xFF) as i32
}

/// Whether `packed` is non-zero, its main key is `vk`, and all its companions are held now
/// (`packed_companions_held`).
pub(crate) fn packed_press_matches(packed: u64, vk: i32) -> bool {
    packed != 0 && packed_main(packed) == vk && packed_companions_held(packed)
}

/// Whether `packed` is non-zero and both its main key and all its companions are held now
/// (`key_is_down`).
pub(crate) fn packed_held(packed: u64) -> bool {
    packed != 0 && key_is_down(packed_main(packed)) && packed_companions_held(packed)
}

/// Whether every companion in `packed` is currently held (`key_is_down`);
/// `packed_companions_held_with` with `key_is_down`.
pub(crate) fn packed_companions_held(packed: u64) -> bool {
    packed_companions_held_with(packed, key_is_down)
}

/// Pure companion check against `is_down`: companion count is `(packed >> 8) & 0xF`, each
/// companion byte at `12 + index * 8`. Used by unit tests and the hook's trigger latch resync
/// (`key_input::latch_holds_a_trigger_chord_with`).
pub(crate) fn packed_companions_held_with(packed: u64, is_down: impl Fn(i32) -> bool) -> bool {
    let count = ((packed >> 8) & 0xF) as usize;
    (0..count).all(|index| is_down(((packed >> (12 + index * 8)) & 0xFF) as i32))
}

/// Whether `vk` is down now: `GetAsyncKeyState` high bit `0x8000`; the low press bit is ignored.
pub(crate) fn key_is_down(vk: i32) -> bool {
    unsafe { GetAsyncKeyState(vk) as u16 & 0x8000 != 0 }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn held(keys: &[i32]) -> impl Fn(i32) -> bool + '_ {
        move |vk| keys.contains(&vk)
    }

    #[test]
    fn a_single_key_is_a_binding_of_one_alternative() {
        let binding = parse_binding("space").expect("space is a key");
        assert_eq!(binding.alternatives.len(), 1);
        assert_eq!(binding.alternatives[0].main(), 0x20);
        assert!(binding.alternatives[0].companions().is_empty());

        assert!(press_matches_with(&binding, 0x20, held(&[0x20])));
        assert!(!binding_press_matches(&binding, 0x07));
        assert!(!press_matches_with(&binding, 0x11, held(&[0x11])));
    }

    #[test]
    fn a_comma_is_another_way_the_binding_can_be_matched() {
        let binding = parse_binding("space,page_down").expect("two keys");
        assert_eq!(binding.alternatives.len(), 2);
        assert!(press_matches_with(&binding, 0x20, held(&[0x20])));
        assert!(press_matches_with(&binding, 0x22, held(&[0x22])));
        assert!(!press_matches_with(&binding, 0x21, held(&[0x21])));
    }

    #[test]
    fn a_chord_is_main_last_and_companions_held() {
        let binding = parse_binding("ctrl+space").expect("a chord");
        assert_eq!(binding.alternatives[0].main(), 0x20);
        assert_eq!(binding.alternatives[0].companions(), &[0x11]);
        assert!(press_matches_with(&binding, 0x20, held(&[0x11, 0x20])));
        assert!(!press_matches_with(&binding, 0x20, held(&[0x20]),));
        assert!(!press_matches_with(&binding, 0x11, held(&[0x11, 0x20]),));

        let binding = parse_binding("ctrl+alt+space").expect("a longer chord");
        assert_eq!(binding.alternatives[0].main(), 0x20);
        assert!(press_matches_with(
            &binding,
            0x20,
            held(&[0x11, 0x12, 0x20])
        ));
        assert!(!press_matches_with(&binding, 0x20, held(&[0x11, 0x20])));
    }

    #[test]
    fn the_last_token_is_the_main_key_even_when_it_is_named_before() {
        let binding = parse_binding("ctrl+ctrl").expect("a chord");
        assert_eq!(binding.alternatives[0].main(), 0x11);
        assert_eq!(binding.alternatives[0].companions(), &[0x11]);
        assert!(press_matches_with(&binding, 0x11, held(&[0x11])));
    }

    #[test]
    fn mouse_buttons_three_to_five_are_keys_and_the_others_are_not() {
        let binding = parse_binding("space,mouse3").expect("a mouse key");
        assert!(press_matches_with(&binding, 0x20, held(&[0x20])));
        assert!(press_matches_with(&binding, 0x04, held(&[0x04])));
        assert!(!press_matches_with(&binding, 0x05, held(&[0x05])));

        let binding = parse_binding("ctrl+mouse4").expect("a mouse chord");
        assert!(press_matches_with(&binding, 0x05, held(&[0x11, 0x05])));
        assert!(!press_matches_with(&binding, 0x05, held(&[0x05])));
        assert_eq!(parse_key("mouse5"), Some(0x06));

        for rejected in ["mouse1", "mouse2", "middle", "bogus", ""] {
            assert_eq!(parse_binding(rejected), None, "{rejected:?} is not a key");
        }
    }

    #[test]
    fn whitespace_case_and_underscores_are_all_the_same_binding() {
        assert_eq!(
            parse_binding(" CTRL + Alt + SPACE "),
            parse_binding("ctrl+alt+space")
        );
        assert_eq!(parse_key("page_down"), Some(0x22));
        assert_eq!(parse_key("page_up"), Some(0x21));
        assert_eq!(parse_key("caps_lock"), Some(0x14));
        assert_eq!(parse_key("  Page_Down  "), Some(0x22));
    }

    #[test]
    fn the_built_in_pin_key_is_the_middle_button_or_space() {
        assert_eq!(parse_key("mouse3"), Some(0x04)); // VK_MBUTTON
        assert_eq!(parse_key("space"), Some(0x20)); // VK_SPACE
        let binding = parse_or_default("", DEFAULT_PIN_KEY);
        assert_eq!(binding.alternatives.len(), 2);
        assert_eq!(binding.alternatives[0].main(), 0x04);
        assert_eq!(binding.alternatives[1].main(), 0x20);
        let packed = packed_binding(&binding);
        assert_eq!(packed_main(packed[0]), 0x04);
        assert_eq!(packed_main(packed[1]), 0x20);
    }

    #[test]
    fn the_built_in_preview_shortcut_is_f7() {
        let binding = parse_or_default("", crate::config::config::DEFAULT_TOGGLE_KEY);
        assert_eq!(binding.alternatives.len(), 1);
        assert_eq!(binding.alternatives[0].main(), 0x76); // VK_F7
        assert!(binding.alternatives[0].companions().is_empty());
    }

    #[test]
    fn an_empty_or_unknown_binding_falls_back_to_its_default() {
        assert_eq!(
            parse_or_default("", DEFAULT_PIN_KEY),
            parse_binding(DEFAULT_PIN_KEY).unwrap()
        );
        assert_eq!(
            parse_or_default("ctrl+nonsense", DEFAULT_TRIGGER_KEY),
            parse_binding(DEFAULT_TRIGGER_KEY).unwrap()
        );
        assert_eq!(
            parse_or_default("alt", DEFAULT_PIN_KEY),
            parse_binding("alt").unwrap()
        );
    }

    /// A rejected spelling falls back to the default its row names: `parse_or_default_saying`
    /// returns each built-in default (`DEFAULT_PIN_KEY`, `DEFAULT_TRIGGER_KEY`,
    /// `DEFAULT_TOGGLE_KEY` — the three `key_input::refresh` binds); an empty/whitespace setting
    /// falls back silently.
    #[test]
    fn a_malformed_setting_falls_back_to_the_default_its_row_names() {
        let pin = parse_or_default_saying("ctrl+nonsense", DEFAULT_PIN_KEY, "pin_key");
        assert_eq!(pin, parse_binding(DEFAULT_PIN_KEY).unwrap());

        let trigger = parse_or_default_saying("ctrl+nonsense", DEFAULT_TRIGGER_KEY, "trigger_key");
        assert_eq!(trigger, parse_binding(DEFAULT_TRIGGER_KEY).unwrap());

        let toggle = parse_or_default_saying(
            "ctrl+nonsense",
            crate::config::config::DEFAULT_TOGGLE_KEY,
            "toggle_key",
        );
        assert_eq!(
            toggle,
            parse_binding(crate::config::config::DEFAULT_TOGGLE_KEY).unwrap()
        );

        // An empty setting is silence rather than a spelling to complain about.
        assert_eq!(
            parse_or_default_saying("  ", DEFAULT_PIN_KEY, "pin_key"),
            parse_binding(DEFAULT_PIN_KEY).unwrap()
        );
    }

    #[test]
    fn an_alternative_is_active_only_when_every_key_of_it_is_held() {
        let binding = parse_binding("ctrl+space,page_down").expect("two alternatives");
        assert!(binding_is_active_with(&binding, held(&[0x11, 0x20])));
        assert!(binding_is_active_with(&binding, held(&[0x22])));
        assert!(!binding_is_active_with(&binding, held(&[0x11])));
        assert!(!binding_is_active_with(&binding, held(&[0x20])));
        assert!(!binding_is_active_with(&binding, held(&[])));
    }

    #[test]
    fn packed_chords_read_back_as_the_alternative_they_came_from() {
        let binding = parse_binding("ctrl+alt+mouse4,space").expect("a binding");
        let packed = packed_binding(&binding);

        assert_eq!(packed_main(packed[0]), 0x05);
        assert_eq!(packed_main(packed[1]), 0x20);
        assert_eq!(packed_main(packed[2]), 0);
        assert!(!packed_press_matches(0, 0x20));
    }
}
