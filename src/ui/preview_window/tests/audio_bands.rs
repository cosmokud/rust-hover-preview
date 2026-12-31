use super::*;

use std::time::Duration;

use windows::Win32::System::Com::{CoInitializeEx, COINIT_APARTMENTTHREADED};

/// Ignored manual probe that opens a real process-loopback capture of this app's own sound
/// (`src/ui/preview_window/audio_meter.rs::output_bands` -> `open_capture`): stream activation,
/// the `AUTOCONVERTPCM` format and packet reads are the part of `audio_meter` no made-up window
/// reaches, and a mistake there is a bubble that never draws a bar. Run by hand where there is an
/// audio device: `cargo test a_real_capture -- --ignored --nocapture`.
#[test]
#[ignore = "opens a real audio stream, which a test run must never do"]
fn a_real_capture_answers_with_bands_and_not_a_refusal() {
    // SAFETY: initializes this test thread's COM apartment for the capture (libtest threads start
    // without one); the HRESULT is ignored (`S_FALSE` when already initialized), same pattern as
    // `src/engines/office_render/worker.rs::worker_main`, and a refused capture fails the
    // assertion below.
    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }

    let bands = audio_meter::output_bands();
    println!("this process's own sound was read as: {bands:?}");

    let bands = bands.expect("this Windows would not let this app's own sound be captured");
    for (band, level) in bands.iter().enumerate() {
        assert!(
            level.is_finite() && (0.0..=1.0).contains(level),
            "the {band} band of a window of real samples read as {level}"
        );
    }
}

/// A full-scale sine at `hz`, the signal `audio_meter::readings` is checked against: a tone lands
/// in the band holding its frequency and is the loudest thing there, so an independent answer
/// exists.
///
/// WHY f64 phase: the absolute angle reaches thousands of radians by the last sample of a window
/// at `RATE`; computing it in f32 loses precision in the angle itself, not only in the rounded
/// sample. Only the final sample is cast to f32.
fn tone(hz: f32, rate: u32, samples: usize) -> Vec<f32> {
    (0..samples)
        .map(|index| {
            let turn = 2.0 * std::f64::consts::PI * hz as f64 * index as f64 / rate as f64;
            turn.sin() as f32
        })
        .collect()
}

/// Capture sample rate in Hz requested from the engine (`audio_meter::RATE`): shared-mode
/// `AUTOCONVERTPCM` resamples to it (`src/ui/preview_window/audio_meter.rs::open_capture`).
const RATE: u32 = 48_000;
/// Analysis window length in samples (`src/ui/preview_window/audio_meter.rs::WINDOW_SAMPLES`).
const WINDOW: usize = audio_meter::WINDOW_SAMPLES;

#[test]
fn a_window_of_one_level_is_all_in_the_first_bin() {
    // `fft` arithmetic directly: a constant window (DC, no frequency) must put all energy in bin
    // 0; a wrong bit-reversal or twiddle scatters it.
    let mut real = [1.0f32; WINDOW];
    let mut imag = [0.0f32; WINDOW];
    audio_meter::fft(&mut real, &mut imag);

    // Unnormalized: the sum of WINDOW ones is 4096, so real[0] == WINDOW.
    assert!(
        (real[0] - WINDOW as f32).abs() < 1.0,
        "the first bin held {}",
        real[0]
    );
    // All other bins are f32 rounding from log2(4096) = 12 butterfly stages, not signal.
    assert!(
        real[1..].iter().all(|bin| bin.abs() < 1.0),
        "a bin away from the first held a frequency"
    );
    assert!(
        imag.iter().all(|bin| bin.abs() < 1.0),
        "a bin away from the first held a frequency"
    );
}

#[test]
fn a_tone_leaves_the_bands_that_do_not_hold_it_alone() {
    // A lone 1 kHz tone must read as band 3 (632..1550 Hz per `audio_meter::BAND_EDGES`) and near
    // nothing in the other bands; a meter that answered everywhere would move with any sound,
    // useless on a 44-logical-px bubble (`PIN_BUBBLE_PIXELS`).
    let (levels, _) = audio_meter::readings(&tone(1_000.0, RATE, WINDOW), RATE, None);

    assert!(
        levels[3] > 0.9,
        "the band that holds a thousand hertz read as {:.3}",
        levels[3]
    );

    for (band, level) in levels.iter().enumerate() {
        if band != 3 {
            assert!(
                *level < 0.1,
                "a lone thousand hertz read as {level:.3} in the {band} band"
            );
        }
    }
}

#[test]
fn a_tone_falls_in_the_band_that_holds_it() {
    // Three tones with known bands (`audio_meter::BAND_EDGES`): 60 Hz -> 0 (40..95), 1 kHz -> 3
    // (632..1550), 12 kHz -> 6 (9500..20000).
    for (hz, band) in [(60.0, 0usize), (1_000.0, 3), (12_000.0, 6)] {
        let (levels, _) = audio_meter::readings(&tone(hz, RATE, WINDOW), RATE, None);
        let loudest = (0..audio_meter::BARS)
            .max_by(|left, right| levels[*left].total_cmp(&levels[*right]))
            .expect("seven bands have a loudest");

        assert_eq!(loudest, band, "a {hz} Hz tone was read as band {loudest}");
        // Full-scale tone sits at the bar top; Hann scalloping (off-bin tones cost under 2 dB)
        // leaves it > 0.9.
        assert!(
            levels[band] > 0.9,
            "a full-scale {hz} Hz tone read as {:.3}",
            levels[band]
        );
    }
}

#[test]
fn silence_is_no_bars_at_all() {
    // Silence must yield all-zero bars: `draw_histogram` draws no bar at level 0, and the mixer
    // peak fallback is also 0 at silence (`src/text/pin_chrome/bubble.rs::draw_histogram`,
    // `peak_bars`).
    assert_eq!(
        audio_meter::readings(&[0.0; WINDOW], RATE, None).0,
        [0.0; audio_meter::BARS]
    );
}

#[test]
fn a_tone_at_half_scale_reads_as_a_lower_bar() {
    // Half amplitude = -6.02 dB = 6/60 of `audio_meter::RANGE_DB`, so the bar sits near 0.90
    // (range 0.85..0.95), below full scale; derived by hand, not from the meter.
    let full = audio_meter::readings(&tone(1_000.0, RATE, WINDOW), RATE, None).0[3];
    let half: Vec<f32> = tone(1_000.0, RATE, WINDOW)
        .into_iter()
        .map(|sample| sample * 0.5)
        .collect();
    let half = audio_meter::readings(&half, RATE, None).0[3];

    assert!(
        (0.85..0.95).contains(&half),
        "a half-scale tone read as {half:.3}, which is not six decibels down"
    );
    assert!(half < full, "a quieter tone read as a taller bar");
}

#[test]
fn a_bass_tone_reads_as_a_pulse_and_a_tone_above_it_as_none() {
    // The card's ripple pulse follows the bass band only (`MIN_BEAT_HZ` 20..=`DEFAULT_BEAT_HZ.top()`
    // 250): 100 Hz drives it, 6 kHz leaves it 0.0, so cymbals and vocals do not beat the ring
    // (`audio_meter::readings`).
    let (_, bass) = audio_meter::readings(&tone(100.0, RATE, WINDOW), RATE, DEFAULT_BEAT_HZ.top());
    assert!(
        bass > 0.9,
        "a full-scale hundred hertz tone read as {bass:.3}"
    );

    let (_, treble) =
        audio_meter::readings(&tone(6_000.0, RATE, WINDOW), RATE, DEFAULT_BEAT_HZ.top());
    assert_eq!(treble, 0.0, "a tone above the bass moved the pulse");
}

#[test]
fn silence_is_no_pulse_at_all() {
    // Silence yields beat 0.0; a machine that refuses capture also gets 0.0 (`output_beat` None ->
    // `unwrap_or(0.0)` in `src/ui/preview_window/event_loop.rs`), which draws the mark at rest
    // with no ripples (`src/text/audio_preview/page.rs::mark`).
    let (_, beat) = audio_meter::readings(&[0.0; WINDOW], RATE, DEFAULT_BEAT_HZ.top());
    assert_eq!(beat, 0.0);
}

#[test]
fn a_quieter_bass_reads_as_a_shorter_travel() {
    // -6.02 dB = 6/36 of `audio_meter::BEAT_DB` (36 dB pulse range), so expect about 5/6 = 0.833
    // of full travel (range 0.78..0.89); derived by hand.
    let (_, full) = audio_meter::readings(&tone(100.0, RATE, WINDOW), RATE, DEFAULT_BEAT_HZ.top());
    let half: Vec<f32> = tone(100.0, RATE, WINDOW)
        .into_iter()
        .map(|sample| sample * 0.5)
        .collect();
    let (_, half) = audio_meter::readings(&half, RATE, DEFAULT_BEAT_HZ.top());

    assert!(
        (0.78..0.89).contains(&half) && half < full,
        "a half-scale bass read as {half:.3} against {full:.3}"
    );
}

#[test]
fn the_pulse_jumps_to_a_louder_window_and_falls_by_the_clock() {
    // `audio_meter::beat_pulse`: a louder window `beat` wins outright (`max`), a drop decays as
    // `shown * exp(-elapsed / BEAT_RELEASE)` so decay follows wall clock, not read count.
    let landed = audio_meter::beat_pulse(0.2, 0.8, Duration::from_millis(33));
    assert!(
        (landed - 0.8).abs() < 1e-6,
        "a hit of eight tenths left the pulse at {landed:.3}"
    );

    // One `BEAT_RELEASE` (150 ms) leaves 0.8/e ~= 0.294; range 0.27..0.32 derived from this, not
    // from the meter.
    let fallen = audio_meter::beat_pulse(0.8, 0.0, Duration::from_millis(150));
    assert!(
        (0.27..0.32).contains(&fallen),
        "one time constant of falling left {fallen:.3} of eight tenths"
    );

    // A sustained bass (0.5) is above the decayed value (0.3 * e^-2), so the pulse holds at 0.5.
    let held = audio_meter::beat_pulse(0.3, 0.5, Duration::from_millis(300));
    assert!(
        (held - 0.5).abs() < 1e-6,
        "a sustained bass left the pulse at {held:.3}"
    );
}

#[test]
fn a_tone_over_the_settings_band_moves_no_pulse() {
    // Band top is the `BeatHz` setting (`src/config/config/setting_types.rs::BeatHz`): default
    // `Top(250)` Hz vs `MAX_BEAT_HZ` 16000, so 1.5 kHz gives 0 pulse at the default top and > 0.9
    // at `Some(16_000)`; `None` (Off) always gives 0.
    let inside = audio_meter::readings(&tone(100.0, RATE, WINDOW), RATE, DEFAULT_BEAT_HZ.top()).1;
    assert!(
        inside > 0.9,
        "a bass tone under the default top read as {inside:.3}"
    );

    let over = audio_meter::readings(&tone(1_500.0, RATE, WINDOW), RATE, DEFAULT_BEAT_HZ.top()).1;
    assert_eq!(over, 0.0, "a tone above the default top moved the pulse");

    // Same tone, wider band: proves the zero above is the band top, not the tone.
    let kept = audio_meter::readings(&tone(1_500.0, RATE, WINDOW), RATE, Some(16_000)).1;
    assert!(
        kept > 0.9,
        "a tone under a band that reaches it read as {kept:.3}"
    );

    let off = audio_meter::readings(&tone(100.0, RATE, WINDOW), RATE, None).1;
    assert_eq!(off, 0.0, "a band that is off read a pulse");
}

#[test]
fn a_fall_comes_home_by_the_clock_and_reaches_rest() {
    // `audio_meter::beat_fade` (playback stopped): decays as `shown * exp(-elapsed / BEAT_FADE)`;
    // one `BEAT_FADE` (400 ms) leaves 0.8/e ~= 0.294, slower than `beat_pulse`'s `BEAT_RELEASE`
    // (150 ms) release.
    let held = 0.8f32;
    let at_once = audio_meter::beat_fade(held, Duration::from_millis(0));
    assert!(
        (at_once - held).abs() < 1e-6,
        "a fall of no time left {at_once:.3}"
    );

    let one = audio_meter::beat_fade(held, Duration::from_millis(400));
    assert!(
        (0.27..0.32).contains(&one),
        "one time constant of falling left {one:.3} of eight tenths"
    );

    let released = audio_meter::beat_pulse(held, 0.0, Duration::from_millis(400));
    assert!(one > released, "a fall was not slower than the release");

    // Below `BEAT_REST` (0.01) `beat_fade` snaps to 0.0 for good, ending the fast-cadence repaint
    // of the fall (`src/ui/preview_window/audio_engine.rs::AUDIO_NAME_REPAINT`).
    assert_eq!(audio_meter::beat_fade(held, Duration::from_secs(2)), 0.0);
}

#[test]
fn a_wait_the_loop_missed_falls_by_a_step_and_not_by_the_whole_of_it() {
    // `audio_meter::beat_step` passes normal frame gaps through whole (the fall follows wall
    // clock): 33 ms stays 33 ms.
    assert_eq!(
        audio_meter::beat_step(Duration::from_millis(33)),
        Duration::from_millis(33)
    );
    // A late frame is clamped to `BEAT_STEP` = `BEAT_FADE / 4` = 100 ms, so a missed wait costs at
    // most e^-0.25 of what remains instead of jumping home.
    assert_eq!(
        audio_meter::beat_step(Duration::from_millis(1_500)),
        Duration::from_millis(100)
    );
    assert_eq!(
        audio_meter::beat_step(Duration::from_secs(5)),
        Duration::from_millis(100)
    );

    // 0.8 * e^-0.25 ~= 0.623 (range 0.60..0.65), derived by hand.
    let held = 0.8f32;
    let stepped =
        audio_meter::beat_fade(held, audio_meter::beat_step(Duration::from_millis(1_500)));
    assert!(
        (0.60..0.65).contains(&stepped),
        "a wait the loop missed took the beat to {stepped:.3} of eight tenths"
    );

    // The uncounted 1.5 s wait would give 0.8 * e^-3.75 ~= 0.019 in one frame (the jump
    // `beat_step` prevents).
    let whole = audio_meter::beat_fade(held, Duration::from_millis(1_500));
    assert!(
        whole < 0.05,
        "the uncounted wait left {whole:.3} of eight tenths"
    );
}
