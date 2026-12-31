use super::*;

/// Hold rule for a pinned sound: `a_sound_that_is_held(paused, player, engine_paused)` is read by both the sound-card play/pause press (`src/ui/preview_window/pin_playback.rs::toggle_pinned_audio`) and the play glyph (`src/ui/preview_window/pin_lifecycle.rs::pinned_audio_chrome`).
///
/// CONTRACT: `paused.is_some() || (player == Player::Native && engine_paused)`.
/// - `Player::Native`: hold is the engine's own `engine_paused` (`video_player::is_paused()`); a paused engine session still exists and reports `is_playing()` true.
/// - `Player::Ffmpeg`: this app ended ffplay to hold it, so `paused = Some(sec)` is the hold; `engine_paused` is irrelevant.
///
/// Regression: asking whether a session exists (`is_playing`) answered "not held" for a paused native session, so a press called `set_paused(true)` again — the sound stayed paused with no way to release it — and the card drew the pause glyph of a held sound.
#[test]
fn a_sound_the_engine_is_holding_is_held_whatever_is_written_down_for_it() {
    // Native: the engine's own answer in both directions (`engine_paused` false -> not held, true -> held);
    // `paused` (this app's ffplay record) is None.
    assert!(
        !a_sound_that_is_held(None, Player::Native, false),
        "a sound the engine is playing is not held, so a press asks it to hold"
    );
    assert!(
        a_sound_that_is_held(None, Player::Native, true),
        "and a sound the engine is holding is held: a paused session is a session that is still \
         there, and only the engine knows it is one"
    );

    // Ffmpeg: this app ended its player to hold it, so the hold is the recorded `paused` second;
    // an `engine_paused` engine session is not this sound's hold.
    assert!(
        a_sound_that_is_held(Some(37.5), Player::Ffmpeg, false),
        "a player of this app's is held at the second it was ended at, and nothing else says so"
    );
    assert!(
        !a_sound_that_is_held(None, Player::Ffmpeg, true),
        "and the engine holding a film of its own is not a sound of this app's being held"
    );

    // End-of-file `Held` hold: `paused = Some(0.0)` stands with no engine session (`engine_paused` false) —
    // the card sits at 0:00 with the play glyph (`src/ui/preview_window/audio_engine.rs::pinned_native_audio_end` -> event_loop Held arm).
    assert!(
        a_sound_that_is_held(Some(0.0), Player::Native, false),
        "a sound held at the end of its file is held, with no session for the engine to be asked \
         about"
    );
}
