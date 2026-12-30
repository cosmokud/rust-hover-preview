//! Sound level meter for this app's own playback: 7 frequency bands, a bass beat pulse, and a
//! mixer-peak fallback for machines without process loopback.
//!
//! Bands come from a process-loopback capture of this process and its children (Media Foundation
//! plays in-process; ffplay/mpv are child processes), so bars reflect only this app's sound and
//! not other windows' audio. Samples become levels and are not persisted or sent anywhere (see
//! `open_capture`).
//!
//! Fallback when capture is unavailable: `output_peak` reads the default output endpoint's mixer
//! peak — one number covering every sound on the machine, not just this app's — so a machine
//! without process loopback (Windows 10 build 20348+) keeps its old peak meter instead of flat
//! bars (see `src/ui/preview_window/pin_bubble.rs::bubble_art` and `output_bands`).
//!
//! No COM apartment is initialized here. The thread-local slots belong to the calling thread;
//! production calls all run on the preview-loop thread, whose MTA apartment is initialized at
//! the top of `src/ui/preview_window/event_loop.rs::run_preview_window` via
//! `crate::readers::pdf_preview::initialize_apartment` and
//! `crate::readers::wic_image::initialize_apartment`.

use super::*;

use std::mem::ManuallyDrop;
use std::sync::{Arc, Condvar, Mutex, OnceLock};
use std::time::{Duration, Instant};

use windows::core::{implement, Interface, HRESULT};
use windows::Win32::Media::Audio::Endpoints::IAudioMeterInformation;
use windows::Win32::Media::Audio::{
    eConsole, eRender, ActivateAudioInterfaceAsync, IActivateAudioInterfaceAsyncOperation,
    IActivateAudioInterfaceCompletionHandler, IActivateAudioInterfaceCompletionHandler_Impl,
    IAudioCaptureClient, IAudioClient, IMMDeviceEnumerator, MMDeviceEnumerator,
    AUDCLNT_BUFFERFLAGS_SILENT, AUDCLNT_SHAREMODE_SHARED, AUDCLNT_STREAMFLAGS_AUTOCONVERTPCM,
    AUDCLNT_STREAMFLAGS_LOOPBACK, AUDIOCLIENT_ACTIVATION_PARAMS, AUDIOCLIENT_ACTIVATION_PARAMS_0,
    AUDIOCLIENT_ACTIVATION_TYPE_PROCESS_LOOPBACK, AUDIOCLIENT_PROCESS_LOOPBACK_PARAMS,
    PROCESS_LOOPBACK_MODE_INCLUDE_TARGET_PROCESS_TREE, VIRTUAL_AUDIO_DEVICE_PROCESS_LOOPBACK,
    WAVEFORMATEX, WAVE_FORMAT_PCM,
};
use windows::Win32::System::Com::{CoCreateInstance, IAgileObject, IAgileObject_Impl, CLSCTX_ALL};
use windows::Win32::System::Variant::VT_BLOB;
use windows_core::PROPVARIANT;

thread_local! {
    /// Meter for this thread's default output endpoint, opened on first ask and cached.
    ///
    /// WHY cached: opening walks the device tree; a bubble repaints every 33 ms while its bars
    /// animate, so opening per repaint would repeat endpoint work with no benefit.
    /// GOTCHA: a failed `open_meter` is NOT cached — the slot stays `None` and the next ask
    /// retries (paying the walk again), so a device plugged in later is found on the next bubble.
    static METER: RefCell<Option<IAudioMeterInformation>> = const { RefCell::new(None) };
    /// Backoff deadline set only after an opened meter's `GetPeakValue` fails (invalidated
    /// endpoint): slot is cleared and `output_peak` returns `None` until this instant. A failed
    /// `open_meter` sets no backoff (see `METER`).
    static METER_BACKOFF_UNTIL: std::cell::Cell<Option<Instant>> = const { std::cell::Cell::new(None) };
}

/// Backoff before retrying after refusal: capture open/ask failure (`Reading::Refused`) and an
/// invalidated meter (`METER_BACKOFF_UNTIL`) wait this long. Short enough that an endpoint or
/// service back after resume is found within a few repaints; long enough to avoid per-repaint
/// activation while gone. (`open_meter` failure itself has no backoff; see `METER`.)
const ENDPOINT_RETRY: Duration = Duration::from_secs(2);

/// Peak level of the default output endpoint's mix (all machine audio, not only this app's),
/// 0.0..=1.0, or `None` when unavailable (no endpoint, refused meter, no COM apartment).
/// UNIT: linear amplitude from `IAudioMeterInformation::GetPeakValue`.
///
/// Fallback only: `src/ui/preview_window/pin_bubble.rs::bubble_art` uses it when `output_bands`
/// returns `None`, and `render_pin_bubble` draws `peak_bars(output_peak().unwrap_or(0.0), ..)`
/// (level 0 => no bars). Never panics or reports.
pub(super) fn output_peak() -> Option<f32> {
    METER.with(|slot| {
        let mut slot = slot.borrow_mut();
        let backing_off =
            METER_BACKOFF_UNTIL.with(|until| until.get().is_some_and(|at| Instant::now() < at));

        if slot.is_none() {
            if backing_off {
                return None;
            }
            *slot = open_meter();
        }

        // SAFETY: `METER` is thread-local and never handed to another thread; `GetPeakValue`
        // reads one value and writes nothing.
        let peak = unsafe { slot.as_ref()?.GetPeakValue() };
        if peak.is_err() {
            // Invalidated endpoint (resume/device change) stays dead: drop the meter and back off
            // before opening a fresh one (see `METER_BACKOFF_UNTIL`).
            *slot = None;
            METER_BACKOFF_UNTIL.with(|until| until.set(Some(Instant::now() + ENDPOINT_RETRY)));
            return None;
        }
        peak.ok()
    })
}

/// Drop this thread's meter and capture and clear `METER_BACKOFF_UNTIL`, so the next ask reopens
/// them from scratch. Caller: resume branch of
/// `src/ui/preview_window/event_loop.rs::run_preview_window` (the preview-loop thread that owns
/// these thread-locals); suspend can invalidate the audio endpoint/service they depend on.
pub(super) fn release_endpoints() {
    METER.with(|slot| {
        if let Ok(mut slot) = slot.try_borrow_mut() {
            *slot = None;
        }
    });
    METER_BACKOFF_UNTIL.with(|until| until.set(None));
    CAPTURE.with(|slot| {
        if let Ok(mut slot) = slot.try_borrow_mut() {
            *slot = None;
        }
    });
}

/// Open `IAudioMeterInformation` on the default output endpoint (`eRender` direction, `eConsole`
/// role — the general default, not the `eCommunications` role chat apps use).
///
/// WHY device meter, not session meter: a session meter would need the player's PID, and playback
/// is Media Foundation in-process or ffplay in a child process; the device meter gives the same
/// answer for either player (see the module note).
fn open_meter() -> Option<IAudioMeterInformation> {
    unsafe {
        let enumerator: IMMDeviceEnumerator =
            CoCreateInstance(&MMDeviceEnumerator, None, CLSCTX_ALL).ok()?;
        let device = enumerator.GetDefaultAudioEndpoint(eRender, eConsole).ok()?;

        device
            .Activate::<IAudioMeterInformation>(CLSCTX_ALL, None)
            .ok()
    }
}

// ------------------------------------------------------------------------ the bands

/// Number of bands (and bars) the bubble draws; tied to `crate::text::pin_chrome::BUBBLE_BARS`
/// so meter and chrome cannot diverge.
pub(super) const BARS: usize = pin_chrome::BUBBLE_BARS;

/// Track edges in hertz (8 edges -> 7 bands): outer bounds 40 Hz..20 kHz, inner borders at the
/// rounded geometric means of equalizer slider centres 60/150/400/1000/2400/6000/15000 Hz.
/// UNIT: hertz, ascending; drawn left-to-right low-to-high by
/// `src/text/pin_chrome/bubble.rs::draw_histogram`.
const BAND_EDGES: [f32; BARS + 1] = [
    40.0, 95.0, 245.0, 632.0, 1_550.0, 3_800.0, 9_500.0, 20_000.0,
];

/// Samples per analysis window: 4096 at `RATE` (48 kHz) = ~85.3 ms.
/// WHY: long enough for ~3.4 cycles of the 40 Hz bottom band so it measures rather than guesses,
/// short enough for the row to follow current playback (well under 0.2 s old).
pub(super) const WINDOW_SAMPLES: usize = 4_096;

/// Bar dynamic range in decibels: 60 dB from full scale (bar 1.0) to silence (bar 0.0), i.e.
/// amplitude 1/1000 at the floor. UNIT: dB (20*log10 amplitude).
/// WHY 60 not 90: over 90 dB a tone 60 dB below full scale would sit at only 1/3 bar height, so
/// audible levels would crowd near the floor.
const RANGE_DB: f32 = 60.0;

/// Beat-pulse dynamic range in decibels: 36 dB from full scale (pulse 1.0) to rest (0.0).
/// WHY narrower than `RANGE_DB`: the pulse travels only a few pixels vs tens for a bar, so 6 dB
/// moves it 1/6 of travel (vs 1/10 over a 60 dB bar range). UNIT: dB.
const BEAT_DB: f32 = 36.0;

/// Time constant for the beat pulse's release decay in `beat_pulse`: a drop falls as
/// `exp(-elapsed / BEAT_RELEASE)` so the pulse tracks sound time, not repaint count.
const BEAT_RELEASE: Duration = Duration::from_millis(150);

/// Time constant for the longer fade-out after playback stops (`beat_fade`): while paused/unread
/// the card's mark falls using only this clock until home. WHY longer than `BEAT_RELEASE`: a stop
/// is not a hit, so ripples settle rather than snapping to rest.
const BEAT_FADE: Duration = Duration::from_millis(400);

/// Fall cut-off threshold: `beat_fade` returns 0.0 below this, ending the fall and (when no other
/// animation keeps the fast cadence) letting the card drop from `AUDIO_NAME_REPAINT` back to
/// `AUDIO_CARD_REPAINT` (`src/ui/preview_window/audio_engine.rs`).
const BEAT_REST: f32 = 0.01;

/// Maximum elapsed time one fall step counts for: `BEAT_FADE / 4` = 100 ms, so one late step
/// multiplies the remaining pulse by `e^-0.25` (~0.78) instead of jumping to the dot
/// (see `beat_step`).
const BEAT_STEP: Duration = Duration::from_millis(BEAT_FADE.as_millis() as u64 / 4);

/// Analyze one window of mono samples: 7 band levels 0.0..=1.0 (lowest band first) and beat
/// 0.0..=1.0 (0.0 when `beat_hz` is `None`/off).
///
/// `beat_hz` is the bass band top in hertz; bottom is `MIN_BEAT_HZ`
/// (`src/config/config/defaults.rs::MIN_BEAT_HZ`). One `fft` spectrum serves all 7 bands (each =
/// loudest bin in its `BAND_EDGES` range, scaled to full-scale sine amplitude) and the beat (loudest
/// bin in `MIN_BEAT_HZ..=beat_hz`, mapped through `BEAT_DB`).
///
/// CONTRACT: analyzes the FIRST `min(samples.len(), WINDOW_SAMPLES)` samples, zero-padded at the
/// front (older side), so a fresh capture reads quiet rather than wrong-length. Callers wanting
/// the newest samples must trim first (`Bands::read` keeps the newest `WINDOW_SAMPLES`).
pub(super) fn readings(samples: &[f32], rate: u32, beat_hz: Option<u32>) -> ([f32; BARS], f32) {
    let count = samples.len().min(WINDOW_SAMPLES);
    if count < 2 {
        return ([0.0; BARS], 0.0);
    }

    // One window + one FFT shared by all 7 bands.
    let window = hann();
    let padding = WINDOW_SAMPLES - count;
    let mut real = [0.0f32; WINDOW_SAMPLES];
    let mut imag = [0.0f32; WINDOW_SAMPLES];
    for (index, sample) in samples[..count].iter().enumerate() {
        real[padding + index] = sample * window[padding + index];
    }

    fft(&mut real, &mut imag);

    // Full-scale sine reference: Hann coherent gain 0.5 * positive-frequency half 0.5 = 0.25 * N
    // magnitude, so scale by 4/N to recover the sine's amplitude (bar top = full scale).
    let scale = 4.0 / WINDOW_SAMPLES as f32;
    let per_hertz = WINDOW_SAMPLES as f32 / rate as f32;
    // Nyquist bin: half the window length; nothing above it in a real FFT.
    let nyquist = WINDOW_SAMPLES / 2;

    let mut levels = [0.0f32; BARS];
    for (level, edges) in levels.iter_mut().zip(BAND_EDGES.windows(2)) {
        // Skip bin 0: DC offset is not sound and must not light the lowest bar.
        let low = (edges[0] * per_hertz).round().max(1.0) as usize;
        let high = ((edges[1] * per_hertz).round() as usize).min(nyquist);
        let mut loudest = 0.0f32;

        for bin in low..=high {
            loudest = loudest.max(real[bin].hypot(imag[bin]));
        }

        *level = bar_level(scale * loudest);
    }

    // Beat: loudest bin in `MIN_BEAT_HZ..=beat_hz` (bottom = lowest speaker note), mapped with
    // `BEAT_DB` rather than `RANGE_DB` (pulse travel is shorter). `None` => skip the walk, beat 0.
    let Some(top) = beat_hz else {
        return (levels, 0.0);
    };
    let first = ((MIN_BEAT_HZ as f32 * per_hertz).ceil() as usize).max(1);
    let last = ((top as f32 * per_hertz).round() as usize).min(nyquist);
    let mut beat = 0.0f32;
    for bin in first..=last {
        beat = beat.max(real[bin].hypot(imag[bin]));
    }

    (levels, decibel_level(scale * beat, BEAT_DB))
}

/// In-place radix-2 Cooley-Tukey FFT: `real`/`imag` become frequency bins, lowest first.
/// ORDER: bit-reversal permutation first, then doubling butterfly stages multiplying by cached
/// twiddles from `turns`. CONTRACT: `real.len() == imag.len() == WINDOW_SAMPLES` (debug assert).
pub(super) fn fft(real: &mut [f32], imag: &mut [f32]) {
    let count = real.len();
    debug_assert_eq!(count, WINDOW_SAMPLES);

    // Bit-reversal permutation: read samples in bit-reversed index order.
    let mut reversed = 0usize;
    for index in 1..count {
        let mut bit = count >> 1;
        while reversed & bit != 0 {
            reversed ^= bit;
            bit >>= 1;
        }
        reversed |= bit;

        if index < reversed {
            real.swap(index, reversed);
            imag.swap(index, reversed);
        }
    }

    let turns = turns();
    let mut length = 2;
    while length <= count {
        let half = length / 2;
        let step = count / length;

        for start in (0..count).step_by(length) {
            for index in 0..half {
                let (cosine, sine) = turns[index * step];
                let next = start + index + half;
                let odd = (real[next], imag[next]);
                let turned = (odd.0 * cosine - odd.1 * sine, odd.0 * sine + odd.1 * cosine);
                let even = (real[start + index], imag[start + index]);

                real[start + index] = even.0 + turned.0;
                imag[start + index] = even.1 + turned.1;
                real[next] = even.0 - turned.0;
                imag[next] = even.1 - turned.1;
            }
        }

        length <<= 1;
    }
}

/// Twiddle table for `fft`: `e^(-2πik/WINDOW_SAMPLES)` for `k` in `0..WINDOW_SAMPLES/2`.
/// Built once in `OnceLock` because the length is fixed and `readings` runs at bubble cadence
/// (~30 Hz while bars animate; `AUDIO_NAME_REPAINT` = 33 ms).
fn turns() -> &'static [(f32, f32)] {
    static TURNS: OnceLock<Vec<(f32, f32)>> = OnceLock::new();

    TURNS.get_or_init(|| {
        (0..WINDOW_SAMPLES / 2)
            .map(|index| {
                let turn = -2.0 * std::f32::consts::PI * index as f32 / WINDOW_SAMPLES as f32;
                (turn.cos(), turn.sin())
            })
            .collect()
    })
}

/// Map linear amplitude to bar height 0.0..=1.0 through `RANGE_DB` (see `decibel_level`).
/// UNIT/example: amplitude 0.1 (-20 dBFS) draws at 2/3 height, not 1/10; 0.001 (-60 dBFS) at 0.
fn bar_level(amplitude: f32) -> f32 {
    decibel_level(amplitude, RANGE_DB)
}

/// Step the beat pulse: `beat.max(shown * exp(-elapsed / BEAT_RELEASE)).clamp(0.0, 1.0)`.
///
/// WHY elapsed-based: reads arrive at the card or bubble cadence, so decay must follow wall clock,
/// not read count. A window still carrying the bass (`beat >= decayed`) stands at `beat`, so a
/// sustained note holds ripples steady instead of flickering them.
pub(super) fn beat_pulse(shown: f32, beat: f32, elapsed: Duration) -> f32 {
    let fallen = shown * (-elapsed.as_secs_f32() / BEAT_RELEASE.as_secs_f32()).exp();

    beat.max(fallen).clamp(0.0, 1.0)
}

/// Fade a pulse after playback stops: `shown * exp(-elapsed / BEAT_FADE)`, snapped to 0.0 below
/// `BEAT_REST`; range 0.0..=1.0.
///
/// CONTRACT: pure function of `(shown, elapsed)`, so cadence-independent; caller clamps elapsed
/// with `beat_step` on cards the loop can return to late
/// (`src/ui/preview_window/event_loop.rs`).
pub(super) fn beat_fade(shown: f32, elapsed: Duration) -> f32 {
    let fallen = shown * (-elapsed.as_secs_f32() / BEAT_FADE.as_secs_f32()).exp();

    if fallen < BEAT_REST {
        0.0
    } else {
        fallen
    }
}

/// Clamp elapsed time handed to `beat_fade` to `BEAT_STEP`: normal frame gaps pass through whole,
/// so the fall follows wall clock; a missed frame (stall/slow tick) counts as one max step so the
/// mark keeps falling instead of jumping to the dot. Card cadence is `AUDIO_NAME_REPAINT` (33 ms)
/// in `src/ui/preview_window/audio_engine.rs`.
pub(super) fn beat_step(elapsed: Duration) -> Duration {
    elapsed.min(BEAT_STEP)
}

/// Map amplitude to 0.0..=1.0: `(20*log10(max(amplitude, 1e-6)) + range_db) / range_db`, clamped;
/// `range_db` maps full scale (0 dB) to 1.0 and `-range_db` to 0.0. Shared by bars and beat.
fn decibel_level(amplitude: f32, range_db: f32) -> f32 {
    let decibels = 20.0 * amplitude.max(1e-6).log10();
    ((decibels + range_db) / range_db).clamp(0.0, 1.0)
}

/// Cached Hann window `0.5 - 0.5*cos(2πi/(WINDOW_SAMPLES-1))` for `readings`.
/// WHY: suppresses spectral leakage so a loud low note does not light high bands (rectangular
/// window hears a tone ~200 Hz below at ~1/20 strength; Hann at ~1/1000). One multiplication per
/// sample per read, shared by all 7 bands.
fn hann() -> &'static [f32; WINDOW_SAMPLES] {
    static WINDOW: OnceLock<[f32; WINDOW_SAMPLES]> = OnceLock::new();

    WINDOW.get_or_init(|| {
        let mut window = [0.0f32; WINDOW_SAMPLES];
        for (index, value) in window.iter_mut().enumerate() {
            let turn = 2.0 * std::f32::consts::PI * index as f32 / (WINDOW_SAMPLES - 1) as f32;
            *value = 0.5 - 0.5 * turn.cos();
        }
        window
    })
}

// --------------------------------------------------------------------- the capture

/// Capture sample rate in hertz, requested from the audio engine for this app's format.
/// WHY fixed: shared-mode `AUTOCONVERTPCM` converts to whatever the client asks for (see
/// `open_capture`), and 48 kHz is a common native engine rate.
const RATE: u32 = 48_000;

/// Capture channels: stereo (2), averaged to mono in `Bands::drain` for the band window.
const CHANNELS: usize = 2;

/// Bytes per capture frame: `CHANNELS` * 16-bit sample (interleaved `i16` LE: L, R).
const FRAME_BYTES: usize = CHANNELS * 2;

/// Capture buffer duration passed to `IAudioClient::Initialize`, in 100 ns units: 2,000,000 =
/// 200 ms (~6 bubble repaints at 33 ms).
/// GOTCHA: an undrained loopback buffer loses old packets; 200 ms gives `Bands::read` polling
/// headroom while remaining a cadence, not a deadline.
const BUFFER: i64 = 2_000_000;

/// Idle gap after which the next `Bands::read` treats the stream as stale: calls `Stop`, clears the
/// sample window, then `Start`s again (see `Bands::read`).
/// GOTCHA: no background timer — if no further read ever arrives, the stream is left running.
const IDLE: Duration = Duration::from_secs(1);

/// Per-read bar decay factor: `shown = level.max(shown * FALL)` in `Bands::read`; 0.75 per read
/// reaches 1/10 height after ~8 reads (~0.26 s at 33 ms cadence). Bars jump up and decay down.
const FALL: f32 = 0.75;

/// Bounded wait for `ActivateAudioInterfaceAsync` completion in `open_capture`: 250 ms.
/// WHY: a working machine answers in ~1-2 ms; this bounds a system that never calls back, which
/// would otherwise block the preview loop and stop the bubble repainting.
const ACTIVATION_WAIT: Duration = Duration::from_millis(250);

/// Band levels of this app's own playback right now: `[f32; BARS]`, 0.0..=1.0, lowest band
/// first, or `None` when process loopback is unavailable/refused/timed out.
///
/// Never panics. `src/ui/preview_window/pin_bubble.rs::bubble_art` falls back to `output_peak`
/// (mixer peak) for Audio art; film bars in `render_pin_bubble` fall back to zeros.
/// A read here passes `beat_hz = None` to `Bands::read`: bars only, and it resets `Bands.beat`
/// to 0.0 (the card's beat is `output_beat`'s own read).
pub(super) fn output_bands() -> Option<[f32; BARS]> {
    capture_reading(|capture| capture.read(None))
}

/// Beat pulse of this app's own playback right now, 0.0..=1.0, read from `MIN_BEAT_HZ..=band`
/// hertz (`band` = `BeatHz::top`, the configured band top), or `None` when capture unavailable.
///
/// Performs its own `Bands::read(Some(band))` (drain + FFT) and returns `Bands::pulse()`; it does
/// not reuse an `output_bands` read — each ask costs a read, and a `None` beat read resets the
/// pulse (`Bands::read`). `BeatHz::Off` yields `None` from `current_beat_hz`, so the card never
/// asks (caller: audio-card branch of `src/ui/preview_window/event_loop.rs`).
pub(super) fn output_beat(band: u32) -> Option<f32> {
    capture_reading(|capture| {
        capture.read(Some(band))?;
        Some(capture.pulse())
    })
}

/// Run `ask` on this thread's `CAPTURE`, opening it on first ask.
///
/// Returns `None` if `open_capture` fails or `ask` returns `None`/fails to start the stream;
/// both latch `Reading::Refused(now)` for `ENDPOINT_RETRY` so a refusal is not retried every
/// repaint (~30 Hz) but is retried after a pause (resume/device change recovery).
fn capture_reading<T>(ask: impl FnOnce(&mut Bands) -> Option<T>) -> Option<T> {
    CAPTURE.with(|slot| {
        let mut slot = slot.borrow_mut();

        if matches!(
            slot.as_ref(),
            Some(Reading::Refused(at)) if at.elapsed() >= ENDPOINT_RETRY
        ) {
            *slot = None;
        }

        if slot.is_none() {
            *slot = Some(match open_capture() {
                Some(capture) => Reading::Bands(capture),
                None => Reading::Refused(Instant::now()),
            });
        }

        let answer = match slot.as_mut()? {
            Reading::Bands(capture) => ask(capture),
            Reading::Refused(_) => return None,
        };

        // A stream that will not start is no stream to answer from again: it goes the same way as
        // a refused open and is tried afresh after the backoff (see `Reading::Refused`).
        if answer.is_none() && matches!(slot.as_ref(), Some(Reading::Bands(_))) {
            *slot = Some(Reading::Refused(Instant::now()));
            return None;
        }

        answer
    })
}

thread_local! {
    /// Process-loopback capture for the preview-loop thread, opened on first ask; a refusal is
    /// retried after `ENDPOINT_RETRY` (see `Reading` and `capture_reading`).
    static CAPTURE: RefCell<Option<Reading>> = const { RefCell::new(None) };
}

/// Capture state for this thread: an open stream, or a refusal timestamped for backoff.
///
/// Refusal (`open_capture` failed or stream failed to start) is remembered for `ENDPOINT_RETRY`,
/// unlike the meter's failed `open_meter` (retried every ask). WHY: a capture activation is
/// expensive per repaint, and process loopback may be absent on this Windows or the endpoint
/// invalidated by sleep; retrying after a pause recovers the latter without retrying every repaint.
enum Reading {
    /// Open stream plus its band window (see `Bands`).
    Bands(Bands),
    /// Refusal at this instant; retry once `ENDPOINT_RETRY` has elapsed.
    Refused(Instant),
}

/// Running process-loopback capture of this app's own sound plus the analysis window state.
struct Bands {
    client: IAudioClient,
    capture: IAudioCaptureClient,
    /// Mono samples of the current window, oldest first (`WINDOW_SAMPLES` f32 = 16 KiB).
    /// CONTRACT: pushed by `drain` and trimmed from the front by `read`; not a ring buffer.
    window: Vec<f32>,
    /// Bar heights as displayed: `shown = level.max(shown * FALL)` (see `FALL`).
    shown: [f32; BARS],
    /// Beat pulse as displayed, stepped by `beat_pulse` on banded reads; 0.0 on `None` reads.
    beat: f32,
    /// Timestamp of the last beat step; pulse decay uses elapsed since here.
    beat_at: Instant,
    /// Timestamp of the last `read` ask; gap > `IDLE` restarts the stream (see `read`).
    asked: Instant,
    /// Timestamp when a packet last delivered frames (silent packets count: the engine reports
    /// silence explicitly rather than delivering nothing). No packets for `IDLE` clears `window`.
    last_packet: Instant,
    /// Whether `IAudioClient::Start` has succeeded since open/failure; `read` stops and restarts
    /// after an `IDLE` gap (stream is stopped, not closed).
    running: bool,
}

impl Bands {
    /// Drain every queued packet, analyze the newest `WINDOW_SAMPLES`, step bar decay and beat,
    /// and return the shown bars; `None` only if `IAudioClient::Start` fails (caller marks Refused).
    ///
    /// CONTRACT: `beat_hz = None` resets `beat` to 0.0 (so turning the setting back on starts
    /// from a live reading, not the tail of an old one); `Some(top)` steps `beat` via `beat_pulse`.
    fn read(&mut self, beat_hz: Option<u32>) -> Option<[f32; BARS]> {
        let idle = self.asked.elapsed() > IDLE;
        self.asked = Instant::now();
        let taken: usize;

        // SAFETY: client/capture are thread-local and never shared; the stream is owned by this struct.
        unsafe {
            if self.running && idle {
                let _ = self.client.Stop();
                self.running = false;
                // Stop leaves stale samples behind; clear them before restarting.
                self.window.clear();
            }

            if !self.running {
                self.client.Start().ok()?;
                self.running = true;
            }

            taken = self.drain();
        }

        if taken > 0 {
            self.last_packet = Instant::now();
        } else if self.last_packet.elapsed() > IDLE {
            // No packets for `IDLE` means the stream stopped (device/service/file ended), not
            // silence — the engine delivers silent flags/frames, not nothing — so clear the window
            // or bars would freeze at the last level.
            self.window.clear();
        }

        if self.window.len() > WINDOW_SAMPLES {
            let oldest = self.window.len() - WINDOW_SAMPLES;
            self.window.drain(..oldest);
        }

        let (levels, beat) = readings(&self.window, RATE, beat_hz);
        for (shown, level) in self.shown.iter_mut().zip(levels) {
            *shown = level.max(*shown * FALL);
        }
        let elapsed = self.beat_at.elapsed();
        self.beat_at = Instant::now();
        self.beat = if beat_hz.is_some() {
            beat_pulse(self.beat, beat, elapsed)
        } else {
            0.0
        };

        Some(self.shown)
    }

    /// Beat value after the `read` that just stepped it (see `beat_pulse`).
    fn pulse(&self) -> f32 {
        self.beat
    }

    /// Drain all queued packets into `window` as mono samples and return the frame count taken.
    ///
    /// CONTRACT: every packet is drained (not just newest); each packet can be any size the
    /// engine chose, and undrained packets are lost when the buffer wraps. Channels are averaged:
    /// `(left + right) / 65536.0` (i16 LE -> -1.0..~1.0). Silent packets push `given` zeros.
    /// On a read error, stop and return frames taken so far; caller checks `last_packet` staleness
    /// in `read` rather than failing the whole capture.
    ///
    /// # Safety
    ///
    /// Caller must be on the thread that created and owns `capture` (the only caller, `read`, is).
    unsafe fn drain(&mut self) -> usize {
        let mut taken = 0usize;

        loop {
            let Ok(frames) = self.capture.GetNextPacketSize() else {
                return taken;
            };
            if frames == 0 {
                return taken;
            }

            let mut data: *mut u8 = std::ptr::null_mut();
            let mut given = 0u32;
            let mut flags = 0u32;
            let Ok(()) = self
                .capture
                .GetBuffer(&mut data, &mut given, &mut flags, None, None)
            else {
                return taken;
            };

            // Silent-flagged packet: engine carries no data; push `given` zeros to keep time advancing.
            if flags & AUDCLNT_BUFFERFLAGS_SILENT.0 as u32 == 0 && !data.is_null() {
                let bytes = std::slice::from_raw_parts(data, given as usize * FRAME_BYTES);
                let (frames, _) = bytes.as_chunks::<FRAME_BYTES>();

                for frame in frames {
                    let left = i16::from_le_bytes([frame[0], frame[1]]) as i32;
                    let right = i16::from_le_bytes([frame[2], frame[3]]) as i32;
                    self.window.push((left + right) as f32 / 65_536.0);
                }
            } else {
                self.window.extend(std::iter::repeat_n(0.0, given as usize));
            }

            let Ok(()) = self.capture.ReleaseBuffer(given) else {
                return taken;
            };
            taken += given as usize;
        }
    }
}

/// Open a process-loopback capture of this process and its children, or `None` on failure.
///
/// Captures exactly this app's playback: Media Foundation in-process, ffplay/mpv children; other
/// windows' audio is excluded (contrast `output_peak`'s whole-machine mixer peak).
///
/// Uses the virtual device `VIRTUAL_AUDIO_DEVICE_PROCESS_LOOPBACK` (`VAD\Process_Loopback`) rather
/// than a real endpoint, so no default output device is queried and capture works without one.
/// Target PID = `std::process::id()` with `PROCESS_LOOPBACK_MODE_INCLUDE_TARGET_PROCESS_TREE`,
/// passed as a `VT_BLOB` `PROPVARIANT` to `ActivateAudioInterfaceAsync`.
///
/// GOTCHA: requests this side's format (16-bit stereo PCM at `RATE`) and relies on
/// `AUDCLNT_STREAMFLAGS_AUTOCONVERTPCM`; `GetMixFormat` returns `E_NOTIMPL` on a process-loopback
/// client, and a fixed format keeps `readings` assumptions valid.
fn open_capture() -> Option<Bands> {
    let params = AUDIOCLIENT_ACTIVATION_PARAMS {
        ActivationType: AUDIOCLIENT_ACTIVATION_TYPE_PROCESS_LOOPBACK,
        Anonymous: AUDIOCLIENT_ACTIVATION_PARAMS_0 {
            ProcessLoopbackParams: AUDIOCLIENT_PROCESS_LOOPBACK_PARAMS {
                TargetProcessId: std::process::id(),
                ProcessLoopbackMode: PROCESS_LOOPBACK_MODE_INCLUDE_TARGET_PROCESS_TREE,
            },
        },
    };

    // Blob points at `params` (not owning it); `params` is a local alive through the wait below.
    let raw = windows_core::imp::PROPVARIANT {
        Anonymous: windows_core::imp::PROPVARIANT_0 {
            Anonymous: windows_core::imp::PROPVARIANT_0_0 {
                vt: VT_BLOB.0,
                wReserved1: 0,
                wReserved2: 0,
                wReserved3: 0,
                Anonymous: windows_core::imp::PROPVARIANT_0_0_0 {
                    blob: windows_core::imp::BLOB {
                        cbSize: std::mem::size_of::<AUDIOCLIENT_ACTIVATION_PARAMS>() as u32,
                        pBlobData: &params as *const _ as *mut u8,
                    },
                },
            },
        },
    };
    // SAFETY: `raw` wraps a VT_BLOB pointing at `params`, which outlives this function's wait.
    // GOTCHA: never drop this `PROPVARIANT` — its Drop calls PropVariantClear, freeing VT_BLOB
    // `pBlobData` via CoTaskMemFree, but `pBlobData` points at stack `params`, so dropping would
    // free stack memory and corrupt the heap later. `ManuallyDrop` prevents that; `params` lives in
    // this frame until the activation has read it.
    let property = ManuallyDrop::new(unsafe { PROPVARIANT::from_raw(raw) });

    let shared = Arc::new((Mutex::new(None::<usize>), Condvar::new()));
    let handler: IActivateAudioInterfaceCompletionHandler = Activated {
        address: Arc::clone(&shared),
    }
    .into();

    // SAFETY: virtual device id is static; `property` blob points at live `params`; `handler`
    // outlives the call and the wait below; `operation` is dropped after the wait.
    let operation = unsafe {
        ActivateAudioInterfaceAsync(
            VIRTUAL_AUDIO_DEVICE_PROCESS_LOOPBACK,
            &IAudioClient::IID,
            Some(&*property),
            &handler,
        )
    }
    .ok()?;

    // Completion arrives on an OS thread via `Activated`; wait on the shared slot with bounded
    // timeout (`ACTIVATION_WAIT`) so a silent system cannot block bubble repaints.
    let (address, ready) = &*shared;
    let address = {
        let left = address.lock().ok()?;
        let (left, waited) = ready
            .wait_timeout_while(left, ACTIVATION_WAIT, |left| left.is_none())
            .ok()?;

        if waited.timed_out() {
            return None;
        }

        *left
    }?;

    // Drop only after completion: the system holds its own handler reference until it calls back,
    // and `operation` carries the result.
    drop(operation);
    drop(handler);

    // SAFETY: `address` came from `Interface::into_raw` in `answered` (ownership transferred,
    // never Released); `from_raw` takes it back here.
    let client: IAudioClient = unsafe { Interface::from_raw(address as *mut std::ffi::c_void) };

    let format = WAVEFORMATEX {
        wFormatTag: WAVE_FORMAT_PCM as u16,
        nChannels: CHANNELS as u16,
        nSamplesPerSec: RATE,
        nAvgBytesPerSec: RATE * CHANNELS as u32 * 2,
        nBlockAlign: (CHANNELS * 2) as u16,
        wBitsPerSample: 16,
        cbSize: 0,
    };

    // SAFETY: shared-mode loopback `Initialize` called once on a fresh client; `format` outlives
    // the call.
    unsafe {
        client
            .Initialize(
                AUDCLNT_SHAREMODE_SHARED,
                AUDCLNT_STREAMFLAGS_LOOPBACK | AUDCLNT_STREAMFLAGS_AUTOCONVERTPCM,
                BUFFER,
                0,
                &format,
                None,
            )
            .ok()?;
        let capture = client.GetService::<IAudioCaptureClient>().ok()?;

        Some(Bands {
            client,
            capture,
            window: Vec::with_capacity(WINDOW_SAMPLES),
            shown: [0.0; BARS],
            beat: 0.0,
            beat_at: Instant::now(),
            asked: Instant::now(),
            last_packet: Instant::now(),
            running: false,
        })
    }
}

/// `IActivateAudioInterfaceCompletionHandler` callback invoked by the system on its own thread.
///
/// CONTRACT: hands the waiter a raw address (`usize`) instead of the COM interface because
/// `IAudioClient` is not `Send`; ownership of the reference is kept and reclaimed by
/// `open_capture` via `Interface::from_raw` (see `answered`).
///
/// GOTCHA: implements `IAgileObject` (free-threaded marker, like the MS sample's `FtmBase`),
/// because the waiting thread blocks on a `Condvar` without pumping messages; a non-agile handler
/// would need marshalling into the creator apartment and never complete.
#[implement(IActivateAudioInterfaceCompletionHandler, IAgileObject)]
struct Activated {
    /// Shared answer slot: raw `IAudioClient` address (`Some`) or `None` on failure; `Condvar`
    /// wakes the waiter.
    address: Arc<(Mutex<Option<usize>>, Condvar)>,
}

impl IActivateAudioInterfaceCompletionHandler_Impl for Activated_Impl {
    fn ActivateCompleted(
        &self,
        operation: Option<&IActivateAudioInterfaceAsyncOperation>,
    ) -> windows_core::Result<()> {
        let address = answered(operation);

        // Wake the waiter even on failure; otherwise it would block until ACTIVATION_WAIT (250 ms)
        // before open_capture gives up.
        if let Ok(mut left) = self.address.0.lock() {
            *left = address;
            self.address.1.notify_all();
        }

        Ok(())
    }
}

impl IAgileObject_Impl for Activated_Impl {}

/// Extract the activated `IAudioClient` from a completed operation as an owned raw address
/// (`Interface::into_raw`), or `None` on any failure (`GetActivateResult` error/`HRESULT`/cast).
fn answered(operation: Option<&IActivateAudioInterfaceAsyncOperation>) -> Option<usize> {
    let mut result = HRESULT(0);
    let mut unknown: Option<windows_core::IUnknown> = None;

    // SAFETY: `operation` is the system-provided operation; the two out-params are valid locals.
    unsafe {
        operation?
            .GetActivateResult(&mut result, &mut unknown)
            .ok()?;
    }
    result.ok().ok()?;

    // `cast` QueryInterfaces to `IAudioClient` (adds its own ref); `unknown` drops at scope end
    // releasing the original, so `into_raw` transfers the single ref the waiter owns.
    let client: IAudioClient = unknown?.cast().ok()?;

    Some(Interface::into_raw(client) as usize)
}
