use super::*;
use crate::config::config::{AudioSeek, DEFAULT_AUDIO_SEEK, DEFAULT_PIN_MODE_AUDIO_SEEK};

/// `Audio Seek` test guard: `put(hover, pin)` sets `crate::CONFIG.audio_seek` / `crate::CONFIG.pin_mode_audio_seek`, and `Drop` restores the previous values so tests in this module do not leak settings into each other.
///
/// ORDER: `put(hover, pin)` — first arg is the hover setting (`audio_seek`), second the pin setting (`pin_mode_audio_seek`).
struct SeekSettings {
    hover: AudioSeek,
    pin: AudioSeek,
}

impl SeekSettings {
    fn put(hover: AudioSeek, pin: AudioSeek) -> Self {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = SeekSettings {
            hover: config.audio_seek,
            pin: config.pin_mode_audio_seek,
        };
        config.audio_seek = hover;
        config.pin_mode_audio_seek = pin;

        was
    }
}

impl Drop for SeekSettings {
    fn drop(&mut self) {
        if let Ok(mut config) = CONFIG.lock() {
            config.audio_seek = self.hover;
            config.pin_mode_audio_seek = self.pin;
        }
    }
}

/// Where a sound starts is two settings: `current_audio_seek()` reads `config.audio_seek` (hover) and `current_pin_mode_audio_seek()` reads `config.pin_mode_audio_seek` (pin); each is read at player start.
///
/// CONTRACT: `src/ui/preview_window/event_loop.rs` starts a hovered sound from `current_audio_seek()`; `src/ui/preview_window/pin_install.rs` starts a pinned sound from `current_pin_mode_audio_seek()`. Test sets them differently and asserts each consult returns its own field.
#[test]
fn a_pinned_sound_starts_where_the_pin_says_a_hover_does_not_have_to() {
    let _room = the_room_to_itself();

    let _settings = SeekSettings::put(AudioSeek::Random, AudioSeek::Middle);
    assert_eq!(
        current_audio_seek(),
        AudioSeek::Random,
        "a hover starts where the hover's setting says"
    );
    assert_eq!(
        current_pin_mode_audio_seek(),
        AudioSeek::Middle,
        "a pin starts where the pin's own setting says, not where the hover's does"
    );

    let _settings = SeekSettings::put(AudioSeek::Remember, AudioSeek::Start);
    assert_eq!(
        current_audio_seek(),
        AudioSeek::Remember,
        "a hover starts where the sound was left, where that is what the hover's setting says"
    );
    assert_eq!(
        current_pin_mode_audio_seek(),
        AudioSeek::Start,
        "a pin starts at the beginning, where that is what the pin's setting says"
    );
}

/// Defaults: `DEFAULT_PIN_MODE_AUDIO_SEEK == AudioSeek::Start` (a pin starts at 0.0), `DEFAULT_AUDIO_SEEK == AudioSeek::Remember` (a hover resumes where left).
///
/// A config naming neither (older file, or default init in `src/config/config/app_config.rs`) gets these; the consults also fall back to them on a poisoned `CONFIG` lock.
#[test]
fn the_two_settings_start_at_their_own_answers() {
    assert_eq!(
        DEFAULT_PIN_MODE_AUDIO_SEEK,
        AudioSeek::Start,
        "a pinned sound starts at the beginning unless the file says otherwise"
    );
    assert_eq!(
        DEFAULT_AUDIO_SEEK,
        AudioSeek::Remember,
        "a hovered sound starts where it was left unless the file says otherwise"
    );
}

/// `position_is_remembered(pinned)` selects `config.pin_mode_audio_seek` for a pin and `config.audio_seek` for a hover, and returns true iff that setting is `AudioSeek::Remember`.
///
/// Caller: `src/ui/preview_window/event_loop.rs` writes the card clock with `audio_seek::remember` only when `position_is_remembered(pinned())`; Start/Middle/Random write nothing. Test sets opposite values and asserts each sound follows only its own setting.
#[test]
fn the_position_written_down_is_what_the_sound_s_own_setting_says() {
    let _room = the_room_to_itself();

    // Each sound follows its own setting: hover reads `audio_seek`, pin reads `pin_mode_audio_seek`;
    // `put(hover, pin)` makes them opposite so neither can pass on the other's answer.
    let _settings = SeekSettings::put(AudioSeek::Start, AudioSeek::Remember);
    assert!(
        position_is_remembered(true),
        "a pinned file's position is written down where the pin's own setting says so, even where the hover's says otherwise"
    );
    assert!(
        !position_is_remembered(false),
        "a hovered file's position is not written down where the hover's setting says otherwise"
    );

    let _settings = SeekSettings::put(AudioSeek::Remember, AudioSeek::Start);
    assert!(
        position_is_remembered(false),
        "a hovered file's position is written down where the hover's own setting says so, even where the pin's says otherwise"
    );
    assert!(
        !position_is_remembered(true),
        "a pinned file's position is not written down where the pin's own setting says otherwise"
    );
}
