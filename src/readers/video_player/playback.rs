//! Engine session API (play/stop/pause/seek/resize/volume/ended) and the file-level probes
//! (`header`, `can_play`/`plays`) that decide whether a session starts; `dimensions` is a
//! test-only `header` wrapper reporting the displayed shape.
//! XREF: parent module doc `src/readers/video_player.rs` for engine/decoding rationale.

use super::frame_copy::{open_stream, presentation_duration, surface, unpack_pair};
use super::session::{Session, Take};
use crate::formats::{codecs, head};
use once_cell::sync::Lazy;
use std::cell::RefCell;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};
use std::time::Duration;
use windows::core::implement;
use windows::Win32::Media::MediaFoundation::{
    IMFAttributes, IMFMediaEngineNotify, IMFMediaEngineNotify_Impl, MFCreateAttributes,
    MFCreateMediaType, MFCreateSourceReaderFromByteStream, MFMediaType_Video, MFVideoFormat_AV1,
    MFVideoFormat_H264, MFVideoFormat_HEVC, MFVideoFormat_MP4V, MFVideoFormat_MPEG2,
    MFVideoFormat_RGB32, MFVideoFormat_Theora, MFVideoFormat_VP90, MFVideoFormat_WMV3,
    MFVideoNormalizedRect, MFARGB, MF_MEDIA_ENGINE_EVENT_ENDED, MF_MEDIA_ENGINE_EVENT_ERROR,
    MF_MEDIA_ENGINE_EVENT_FIRSTFRAMEREADY, MF_MT_FRAME_RATE, MF_MT_FRAME_SIZE, MF_MT_MAJOR_TYPE,
    MF_MT_PIXEL_ASPECT_RATIO, MF_MT_SUBTYPE, MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING,
    MF_SOURCE_READER_FIRST_VIDEO_STREAM,
};

/// Letterbox fill colour passed to `IMFMediaEngine::TransferVideoFrame`: opaque black
/// (`rgbAlpha = 255`).
///
/// The preview box is placed at the picture's displayed shape (probe crop's `displayed_shape`
/// when a crop is settled, else the frame's — see
/// `src/ui/preview_window/video_probe.rs::probe_video_geometry`), so ordinary previews fill
/// their own edges and never hit this. Only a box reshaped later — a pinned window dragged by
/// its edges — lets the engine scale into it and pad; padding is opaque black because video is
/// an opaque rectangle, not the compositor's backdrop.
pub(super) const BORDER: MFARGB = MFARGB {
    rgbBlue: 0,
    rgbGreen: 0,
    rgbRed: 0,
    rgbAlpha: 255,
};

/// Give-up bound for a queued seek waiting on the engine's ready state (`Session::take_pending`).
/// UNIT: 3 s measured from session start (`Session::began`), not from the seek.
///
/// Reading a container header is sub-second work; this only bounds a file the engine never
/// reaches `MF_MEDIA_ENGINE_READY_HAVE_METADATA` on. On expiry `pending_seek` is dropped and
/// the sound stays at its beginning instead of retrying on every `apply_seek` tick.
pub(super) const SEEK_GIVE_UP: Duration = Duration::from_secs(3);

/// Give-up bound for a session to deliver its first frame before the engine is treated as
/// failing at the file rather than slow. UNIT: 3 s from `Session::began`.
///
/// Sub-second work on a local file; generous on purpose because expiry feeds `engine_is_failing`
/// and `a_video_only_retry_failed`, after which the app marks the file unplayable
/// (`mark_unplayable`) and routes it to the next player (ffplay where installed); a merely slow
/// start would lose the engine that could have drawn it.
pub(super) const FIRST_FRAME_GIVE_UP: Duration = Duration::from_secs(3);

/// Consecutive refused frame transfers (`Session::transfer_failures`) before the session is
/// marked failed. UNIT: tick count at `FRAME_WAIT_MS` = 16 ms
/// (`src/ui/preview_window/tick.rs`) -> 188 * 16 ms = 3.008 s, the nearest whole tick >=
/// `FIRST_FRAME_GIVE_UP`; `tests::a_transfer_that_keeps_failing_is_a_session_that_has_failed`
/// pins that equality.
///
/// One failed transfer is ordinary (seek to an undecoded frame, loop landing on its start, a
/// gap); only a run is a fault. Counted in ticks so no tick rate is assumed; matched to
/// `FIRST_FRAME_GIVE_UP`'s 3 s so "engine cannot draw this file" arrives in about the same time
/// as "engine has not drawn this file". A much shorter bound would hand good films to ffplay on
/// a quarter-second network hiccup.
///
/// Targets the symptomless freeze: after one frame the DXGI device manager refuses every later
/// transfer while the engine reports nothing (see "Where the decoding happens" in
/// `src/readers/video_player.rs`).
pub(super) const TRANSFER_FAILURES_GIVE_UP: u32 = 188;

/// Whether a consecutive-refusal run has reached `TRANSFER_FAILURES_GIVE_UP` (the count above).
///
/// Pure function of one number, not of a session/clock, so tests can ask it: the run is the
/// evidence, and a session that took a seek to get here has no useful start moment to measure a
/// gap against.
pub(super) fn a_run_of_refusals_is_a_failure(run: u32) -> bool {
    run >= TRANSFER_FAILURES_GIVE_UP
}

/// Box/picture size ratio above which this side resamples instead of letting the engine scale.
/// UNIT: multiplier 1.02 (+2%, one part in fifty).
///
/// Two engines, very different cost: engine scaling is GPU work inside the frame it already
/// writes (unmeasurable here); this side's share is scalar bilinear over every frame pixel on
/// the preview thread (`super::frame_copy::scale_rows`). Hence a threshold, not `box > picture`:
/// a 4K file on a 4K display via `fit` lands ~1% over (e.g. 3878x2182 for 3840x2160) and must
/// stay on the engine. Layout rounds integer scales (e.g. 1920 at 50% = 960), so a hair threshold
/// would fire on nearly every file below 100%; 2% clears that rounding and stays far below
/// enlargements worth resampling (see
/// `tests::only_an_enlargement_worth_the_resampler_comes_to_this_side`).
const ENLARGEMENT_WORTH_RESAMPLING: f64 = 1.02;

/// `IMFMediaEngineNotify` sink; `MF_MEDIA_ENGINE_CALLBACK` is required in every engine mode and
/// `Session::begin` always sets it.
///
/// Only these events are acted on, each by storing `Release` into an `Arc<AtomicBool>` (the
/// callback runs on an engine-owned thread and touches nothing else):
/// - `MF_MEDIA_ENGINE_EVENT_ERROR` -> `failed`: the engine has nothing left to hand over;
///   `is_playing` and `Session::copy_into` stop trusting the session.
/// - `MF_MEDIA_ENGINE_EVENT_FIRSTFRAMEREADY` -> `first_frame`: the only proof a picture exists
///   to take; gates `Session::copy_into` (see
///   `tests::only_the_engines_own_report_of_a_first_frame_is_taken_as_one`).
/// - `MF_MEDIA_ENGINE_EVENT_ENDED` -> `ended`: only fires when the engine was asked not to loop;
///   read by `audio_ended` and `Session::copy_into`.
///
/// Other events are ignored.
#[implement(IMFMediaEngineNotify)]
pub(super) struct Notify {
    /// Engine-reported fatal error (`MF_MEDIA_ENGINE_EVENT_ERROR`), stored `Release`.
    pub(super) failed: Arc<AtomicBool>,
    /// Engine decoded and handed over a frame (`MF_MEDIA_ENGINE_EVENT_FIRSTFRAMEREADY`), stored
    /// `Release`; proves a picture exists to take.
    pub(super) first_frame: Arc<AtomicBool>,
    /// Engine played the file to its end (`MF_MEDIA_ENGINE_EVENT_ENDED`), stored `Release`. Only
    /// ever set for a session asked not to loop (a looping engine never ends); cleared by
    /// `Session::seek`.
    pub(super) ended: Arc<AtomicBool>,
}

impl IMFMediaEngineNotify_Impl for Notify_Impl {
    fn EventNotify(&self, event: u32, param1: usize, param2: u32) -> windows::core::Result<()> {
        // ERROR -> failed; this engine has nothing left to hand over.
        if event == MF_MEDIA_ENGINE_EVENT_ERROR.0 as u32 {
            let _ = (param1, param2);
            self.failed.store(true, Ordering::Release);
        }

        // FIRSTFRAMEREADY -> first_frame; the only proof a picture exists to take.
        if event == MF_MEDIA_ENGINE_EVENT_FIRSTFRAMEREADY.0 as u32 {
            self.first_frame.store(true, Ordering::Release);
        }

        // ENDED -> ended; only for a non-looping session. A flag, not a stop: the engine
        // stays ready to be asked for frames/position.
        if event == MF_MEDIA_ENGINE_EVENT_ENDED.0 as u32 {
            let _ = (param1, param2);
            self.ended.store(true, Ordering::Release);
        }

        Ok(())
    }
}

// The engine session owned by the preview thread, if any.
//
// INVARIANT: thread-local only — the preview thread is the sole production caller of
// play/play_audio/copy_frame_into/resize/stop, and a media engine belongs to the COM apartment
// that created it. Threads that must agree on *which* engine plays a video (video probe worker,
// layout, preview thread) ask `crate::ui::preview_window::video_hw::resolve_video_engine` /
// `video_route` (`named_for_the_media_engine` -> `plays`), never this slot.
thread_local! {
    static SESSION: RefCell<Option<Session>> = const { RefCell::new(None) };
}

/// Displayed size of `path` (`displayed_shape` of the raw frame and its pixel aspect); `None`
/// if the media stack cannot open the file (no video media type, zero frame size, MF down).
///
/// Test-only: compiled under `#[cfg(test)]` only (the `src/readers/video_player.rs` re-export is
/// `#[cfg(test)]` too). Production geometry goes through `header` in
/// `src/ui/preview_window/video_probe.rs::probe_video_geometry` (and
/// `src/ui/preview_window/custom_preview.rs::base_size`). Only caller: `tests::video_take_cost`
/// (a bare size for a perf run of the frame pipeline).
///
/// `header` opens a source reader, reads the first video stream's native media type and drops
/// it: a header parse, no player or decoder chain.
#[cfg(test)]
pub fn dimensions(path: &Path) -> Option<(u32, u32)> {
    let header = header(path)?;

    Some(displayed_shape(
        header.frame_width,
        header.frame_height,
        header.aspect,
    ))
}

/// Container facts about a film from Media Foundation's source reader (not FFprobe): raw frame
/// size, pixel aspect, presentation duration, codec name and frame rate.
///
/// WHY: shape and length are needed before any player starts and must not depend on FFprobe;
/// `header` opens the reader, reads the first video stream's native media type, asks the media
/// source for `MF_PD_DURATION` (`presentation_duration`) and drops it. Consumers: the geometry
/// probe for Native/mpv routes (`src/ui/preview_window/video_probe.rs::probe_video_geometry`)
/// and the custom preview size fallback (`src/ui/preview_window/custom_preview.rs::base_size`).
///
/// CONTRACT: no decoder chain is built here (unlike `can_play`), so a file this machine cannot
/// decode can still yield a header.
#[derive(Clone, Copy)]
pub struct Header {
    /// Raw frame size in file pixels; NOT the displayed size — apply `aspect` via
    /// `displayed_shape`.
    pub frame_width: u32,
    pub frame_height: u32,
    /// Pixel aspect `(n, d)` as stated; `(1, 1)` when absent or either part is 0.
    pub aspect: (u32, u32),
    /// Container presentation length in seconds (`presentation_duration`); `None` if unstated.
    pub duration: Option<f64>,
    /// Codec display name from `codec_name` (`H.264`, `H.265`, `VP9`, `AV1`, ...); feeds verbose
    /// caption facts through `VideoHeader.codec`.
    pub codec: Option<&'static str>,
    /// Media-type frame rate (numerator / denominator); `None` if either part is 0. Feeds verbose
    /// caption facts through `VideoHeader.fps`.
    pub fps: Option<f64>,
}

/// Display name for a Media Foundation video subtype GUID, or `None` if unnamed.
///
/// Same video formats as the Components rows in `src/formats/codecs.rs::video` (H.264, HEVC,
/// VP9, AV1, MPEG-2, MPEG-4/WMV, Theora); unknown subtypes stay `None` (no guessing).
fn codec_name(subtype: windows::core::GUID) -> Option<&'static str> {
    if subtype == MFVideoFormat_H264 {
        Some("H.264")
    } else if subtype == MFVideoFormat_HEVC {
        Some("H.265")
    } else if subtype == MFVideoFormat_VP90 {
        Some("VP9")
    } else if subtype == MFVideoFormat_AV1 {
        Some("AV1")
    } else if subtype == MFVideoFormat_MPEG2 {
        Some("MPEG-2")
    } else if subtype == MFVideoFormat_MP4V {
        Some("MPEG-4")
    } else if subtype == MFVideoFormat_WMV3 {
        Some("WMV3")
    } else if subtype == MFVideoFormat_Theora {
        Some("Theora")
    } else {
        None
    }
}

/// Read `path`'s container header through Media Foundation (see [`Header`]); `None` if MF is not
/// started, the stream/reader/native video media type cannot be opened, or frame size is 0.
///
/// CONTRACT: raw frame size + aspect ratio (not `displayed_shape`), container duration, codec
/// name and fps; builds no decoder chain.
pub fn header(path: &Path) -> Option<Header> {
    if !codecs::mf_started() {
        return None;
    }

    let byte_stream = open_stream(path)?;
    let reader =
        unsafe { MFCreateSourceReaderFromByteStream(&byte_stream, None::<&IMFAttributes>) }.ok()?;
    let media_type =
        unsafe { reader.GetNativeMediaType(MF_SOURCE_READER_FIRST_VIDEO_STREAM.0 as u32, 0) }
            .ok()?;

    let frame = unsafe { media_type.GetUINT64(&MF_MT_FRAME_SIZE) }.ok()?;
    let (frame_width, frame_height) = unpack_pair(frame);
    if frame_width == 0 || frame_height == 0 {
        return None;
    }

    // CONTRACT: absent/unusable ratio -> (1, 1) square pixel; `displayed_shape` relies on it.
    let aspect = unsafe { media_type.GetUINT64(&MF_MT_PIXEL_ASPECT_RATIO) }
        .ok()
        .map(unpack_pair)
        .filter(|(n, d)| *n > 0 && *d > 0)
        .unwrap_or((1, 1));

    // UNIT: packed (numerator, denominator) via `unpack_pair`; either part 0 -> None.
    let fps = unsafe { media_type.GetUINT64(&MF_MT_FRAME_RATE) }
        .ok()
        .map(unpack_pair)
        .filter(|(numerator, denominator)| *numerator > 0 && *denominator > 0)
        .map(|(numerator, denominator)| numerator as f64 / denominator as f64);

    let codec = unsafe { media_type.GetGUID(&MF_MT_SUBTYPE) }
        .ok()
        .and_then(codec_name);

    Some(Header {
        frame_width,
        frame_height,
        aspect,
        duration: presentation_duration(&reader),
        codec,
        fps,
    })
}

/// Displayed `(width, height)` for a frame of `width x height` with pixel aspect `aspect`
/// (`(n, d)`): `n > d` stretches width, `n < d` stretches height.
///
/// Both players get the aspect from different places (source reader here; FFprobe's
/// `sample_aspect_ratio` in `src/ui/preview_window/video_probe.rs`) and apply this one rule.
/// INVARIANT: zero size/aspect or `n == d` returns the input unchanged; otherwise both
/// output axes are >= 1.
pub fn displayed_shape(width: u32, height: u32, aspect: (u32, u32)) -> (u32, u32) {
    let (n, d) = (u64::from(aspect.0), u64::from(aspect.1));
    if width == 0 || height == 0 || n == 0 || d == 0 || n == d {
        return (width, height);
    }

    // Round half up; `max(1)` so a downscale never yields a zero axis.
    if n > d {
        let shown = ((u64::from(width) * n + d / 2) / d) as u32;
        (shown.max(1), height)
    } else {
        let shown = ((u64::from(height) * d + n / 2) / n) as u32;
        (width, shown.max(1))
    }
}

/// Crop rectangle of a raw video frame (geometry probe's cropdetect result), in file pixels,
/// plus the raw frame it lies within.
///
/// Both players are told it in their own terms: ffplay as a `vf` filter in pixels, the media
/// engine as `source_rect` normalized over the raw frame. The probe sizes the box at the crop's
/// displayed shape (`displayed_shape(crop.width, crop.height, aspect)`), so a whole frame drawn
/// into it is scaled down and padded with `BORDER` on the sides the file's bars left over.
/// XREF: `src/ui/preview_window/video_probe.rs::probe_video_geometry`.
#[derive(Clone, Copy)]
pub struct Crop {
    pub x: u32,
    pub y: u32,
    pub width: u32,
    pub height: u32,
    /// Raw frame the rectangle lies within; `source_rect` normalizes against this.
    pub frame_width: u32,
    pub frame_height: u32,
}

/// What a video preview draws from: displayed size (`width`/`height`) plus optional `crop`.
///
/// CONTRACT: `width`/`height` are what `scales_here` compares the box against (box larger by
/// `ENLARGEMENT_WORTH_RESAMPLING` on either axis -> this side resamples; otherwise the engine
/// fills the box). `crop` becomes the session's `source` via `source_rect`. A sound passes
/// `Picture::default()` (0 x 0, no crop).
#[derive(Clone, Copy, Default)]
pub struct Picture {
    /// Displayed size at 100% (frame or crop shape); other scales are a share of this. A sound
    /// has 0 x 0 and no picture.
    pub width: u32,
    pub height: u32,
    /// Where in the frame the picture is taken from when the file carries its own bars; told to
    /// both players (see [`Crop`]).
    pub crop: Option<Crop>,
}

/// Normalizes `Crop` into the `MFVideoNormalizedRect` for `TransferVideoFrame`; `None` if the
/// crop or the frame has a zero axis.
///
/// GOTCHA: normalized over the RAW frame (`Crop::frame_width/frame_height`) while the transfer
/// surface is the displayed shape (`Picture::width/height`, pixel aspect already applied by
/// `displayed_shape`). The rectangle is cut in raw-frame pixels and drawn into a surface sized
/// to the displayed shape.
pub(super) fn source_rect(crop: Crop) -> Option<MFVideoNormalizedRect> {
    if crop.width == 0 || crop.height == 0 || crop.frame_width == 0 || crop.frame_height == 0 {
        return None;
    }

    let frame_width = crop.frame_width as f32;
    let frame_height = crop.frame_height as f32;

    Some(MFVideoNormalizedRect {
        left: crop.x as f32 / frame_width,
        top: crop.y as f32 / frame_height,
        right: (crop.x + crop.width) as f32 / frame_width,
        bottom: (crop.y + crop.height) as f32 / frame_height,
    })
}

/// Start playing `path` into a `width x height` box at `volume` percent, from `picture`.
///
/// Scaling split (`scales_here` + `ENLARGEMENT_WORTH_RESAMPLING`): a box larger than the picture
/// on either axis by > 2% -> engine delivers at picture size into a picture-sized surface and
/// this side resamples (`super::frame_copy::resample_locked` -> `scale_rows`); otherwise the
/// engine fills the box and `copy_locked` copies. A preview drawn a per cent above 100% stays on
/// the copy path deliberately (a hundredth of a pixel is not worth resampling a whole film).
///
/// CONTRACT: stops any running session first (`stop`); zero width/height or MF not started
/// returns with no session. Failure to begin leaves no session; callers check [`is_playing`].
/// Forwards `picture`, `volume`, `loop_` and `video_only = false` to `Session::begin`.
pub fn play(path: &Path, width: u32, height: u32, volume: u32, picture: Picture, loop_: bool) {
    stop();

    if width == 0 || height == 0 || !codecs::mf_started() {
        return;
    }

    if let Some(session) = Session::begin(
        path,
        Some((width, height)),
        picture,
        volume,
        0.0,
        loop_,
        false,
    ) {
        SESSION.with(|slot| *slot.borrow_mut() = Some(session));
    }
}

/// Rebuild the running video session as picture-only: audio streams deselected
/// (`Session::begin` -> `deselect_audio_streams`) and `MF_MEDIA_ENGINE_CONTINUE_ON_CODEC_ERROR`
/// set, muted at volume 0.
///
/// WHY: Windows 11 24H2+ ships no AC-3/E-AC-3 decoder; a file carrying one fails the engine
/// before its first frame (error event). Where a fallback player is available the file is handed
/// to ffplay instead (`video_hw::a_player_fallback_is_available` -> `mark_unplayable`); where not,
/// this is the native answer: same file/box/picture, silent.
///
/// CONTRACT: `true` iff a picture-only session began. At most once per session: `false` when no
/// session, no surface (`bitmap.is_none()`, i.e. a sound), or `session.video_only` already set.
/// On success the caller keeps waiting for a first frame; the placeholder frame buffer in
/// `CURRENT_MEDIA` (`MediaData::frames`, written by `MediaData::take_native_video_frame`) is what
/// the retried engine's frames are copied into.
pub fn retry_video_only() -> bool {
    SESSION.with(|slot| {
        let mut slot = slot.borrow_mut();
        let Some(current) = slot.as_ref() else {
            return false;
        };
        if current.bitmap.is_none() || current.video_only {
            return false;
        }

        let path = current.path.clone();
        let (width, height) = (current.width, current.height);
        let picture = Picture {
            width: current.picture.0,
            height: current.picture.1,
            crop: current.crop,
        };
        let loop_ = current.loop_;

        if let Some(mut old) = slot.take() {
            old.shut_down();
            // Drop order: `engine` is declared before `byte_stream`, so the player is released
            // before the stream it reads from.
        }

        // Volume 0 -> muted session; `video_only` sets CONTINUE_ON_CODEC_ERROR so the engine
        // keeps drawing video when the missing stream is audio.
        if let Some(session) =
            Session::begin(&path, Some((width, height)), picture, 0, 0.0, loop_, true)
        {
            *slot = Some(session);
            true
        } else {
            false
        }
    })
}

/// Start `path` as a sound at `volume` percent, `start` seconds in; no surface (audio only) and
/// loops per `loop_`.
///
/// CONTRACT: stops any running session first (`stop`); if MF is not started or `Session::begin`
/// fails, leaves no session ([`is_playing`] reports it and the card stands alone). `start` is
/// caller-computed seconds (`src/readers/audio_seek.rs::start_position`); 0 = beginning. `loop_`
/// is the caller's loop switch (`audio_engine::pin_audio_loops`); a non-looping engine fires
/// `ENDED`, which `audio_ended` reads.
pub fn play_audio(path: &Path, volume: u32, start: f64, loop_: bool) {
    stop();

    if !codecs::mf_started() {
        return;
    }

    // A sound has no picture/crop: `Picture::default()` (0 x 0) -> `scales_here` false.
    if let Some(session) =
        Session::begin(path, None, Picture::default(), volume, start, loop_, false)
    {
        SESSION.with(|slot| *slot.borrow_mut() = Some(session));
    }
}

/// Pause or resume the running engine session; no-op with no session.
///
/// WHY the engine's own Pause()/Play(): playback is decoded ahead of the clock, so stopping only
/// drawing would keep audio playing. Callers: pin transport/key toggle
/// (`pin_playback::toggle_pinned_playback`, `toggle_pinned_audio`), pin bubble park/restore
/// (`pin_bubble::bubble_playback_to_park`, `put_back_bubble_playback`), native pass-end hold
/// (`video_retire::answer_native_pass_end`).
///
/// Clears `session.drawn` so the next tick redraws even if the engine hands back the last pts.
pub fn set_paused(paused: bool) {
    SESSION.with(|slot| {
        let mut slot = slot.borrow_mut();
        let Some(session) = slot.as_mut() else {
            return;
        };

        let engine = &session.engine;
        let _ = unsafe {
            if paused {
                engine.Pause()
            } else {
                engine.Play()
            }
        };

        // Pause may hand over a frame whose pts equals the last drawn one; force the next
        // tick to redraw (`drawn = None`) rather than risk missing the held frame.
        session.drawn = None;
    });
}

/// Set the running engine's level to `volume` percent (clamped to 100); returns whether a
/// session was there to take it.
///
/// `0` -> `SetMuted(true)`; otherwise unmute and `SetVolume(volume.min(100) / 100.0)` — the same
/// mute-at-0 convention as `Session::begin`. Called live as the pin's volume knob moves
/// (`src/ui/preview_window/pin_chrome_layout.rs`); applies immediately, unlike `seek` (queued in
/// `pending_seek`).
///
/// CONTRACT: the bool matters — callers record `playing_at` only when true
/// (`pin_chrome_layout::set_pin_volume` / `settle_pin_volume`); a level claimed for a session
/// already gone is never owed back. No session -> `false` (normal, not an error).
pub fn set_volume(volume: u32) -> bool {
    SESSION.with(|slot| {
        let slot = slot.borrow();
        let Some(session) = slot.as_ref() else {
            return false;
        };

        let engine = &session.engine;
        unsafe {
            if volume == 0 {
                let _ = engine.SetMuted(true);
            } else {
                let _ = engine.SetMuted(false);
                let _ = engine.SetVolume(f64::from(volume.min(100)) / 100.0);
            }
        }

        true
    })
}

/// Queue a seek to `seconds` into the file on the running session; no-op with no session.
///
/// Callers: pinned transport scrub (`pin_playback::seek_pinned_playback`,
/// `pin_chrome_layout::settle_pinned_audio_seek`), native pass-end hold
/// (`video_retire::answer_native_pass_end`), deferred start-position seek (`event_loop`, once
/// the share of an unknown length lands). Goes through `Session::seek` (clears `ended`, clamps
/// to >= 0, stores `pending_seek`, tries immediately); applied on the first tick the engine
/// reaches `HAVE_METADATA` via `apply_seek`. A sound whose file is gone by then is already over.
pub fn seek(seconds: f64) {
    SESSION.with(|slot| {
        if let Some(session) = slot.borrow_mut().as_mut() {
            session.seek(seconds);
        }
    });
}

/// Resize the video session's box to `width x height`; no-op for sounds (`bitmap.is_none()`),
/// zero size, or unchanged size.
///
/// The engine is told nothing: it writes into whatever rect `TransferVideoFrame` names, so only
/// the surface may need remaking:
/// - `scales_here` true -> surface is `session.picture` (fixed); box changes need no new bitmap.
/// - `scales_here` false -> surface must equal the box (the engine writes where told), so a
///   changed box remakes it.
///
/// Also clears `session.drawn` so the next tick redraws at the new box size.
pub fn resize(width: u32, height: u32) {
    SESSION.with(|slot| {
        let mut slot = slot.borrow_mut();
        let Some(session) = slot.as_mut() else {
            return;
        };

        // A sound has no surface to resize.
        if session.bitmap.is_none() {
            return;
        }

        if session.width == width && session.height == height || width == 0 || height == 0 {
            return;
        }

        let scaled = scales_here(session.picture, width, height);

        // Remake the surface whenever the engine scales (surface = box) or scaling just moved to
        // this side (surface = picture).
        if !scaled || scaled != session.scaled {
            let size = if scaled {
                session.picture
            } else {
                (width, height)
            };

            let Some(bitmap) = surface(size.0, size.1) else {
                return;
            };

            session.bitmap = Some(bitmap);
        }

        session.scaled = scaled;
        session.width = width;
        session.height = height;

        // The caller's current frame was drawn at the old box size; force the next tick to
        // deliver a redraw regardless of pts.
        session.drawn = None;
    });
}

/// Whether this side resamples the picture into the box rather than letting the engine scale
/// it: true when EITHER axis exceeds the picture's by `ENLARGEMENT_WORTH_RESAMPLING` (1.02).
///
/// WHY threshold: costs differ wildly (scalar bilinear on the preview thread via `scale_rows`
/// vs engine scaling inside the frame it already writes; see `play`), so a box one pixel wider
/// than the picture must not resample a whole film for a hundredth of a pixel. At 100% the box
/// is the picture itself and nothing scales.
///
/// OR rather than AND: non-square pixels stretch one axis at every size, and then the same
/// sampler should handle both directions. A `(0, 0)` picture (a sound) -> `false`.
pub(super) fn scales_here(picture: (u32, u32), width: u32, height: u32) -> bool {
    picture.0 > 0
        && picture.1 > 0
        && (f64::from(width) > f64::from(picture.0) * ENLARGEMENT_WORTH_RESAMPLING
            || f64::from(height) > f64::from(picture.1) * ENLARGEMENT_WORTH_RESAMPLING)
}

/// Path of the file the running session plays, if any.
///
/// Callers compare it to a target and reuse the session instead of restarting it: `event_loop`
/// resizes instead of replaying the same file; `audio_engine` treats the same sound as playing;
/// `mark_unplayable` stops only the session playing its path.
pub fn playing_path() -> Option<PathBuf> {
    SESSION.with(|slot| slot.borrow().as_ref().map(|session| session.path.clone()))
}

/// Whether a session exists and is not marked failed (`Session::failed`); covers video and
/// sound sessions.
///
/// Also answers "did the `play`/`play_audio` I just called start?". Does NOT consider `ended`:
/// an ended non-looping session still answers `true` until stopped or replaced.
pub fn is_playing() -> bool {
    SESSION.with(|slot| {
        slot.borrow()
            .as_ref()
            .is_some_and(|session| !session.failed.load(Ordering::Acquire))
    })
}

/// Whether the running engine session carries a loop of its own: the `loop_` it was begun with
/// (`Session::begin` -> `engine.SetLoop(loop_)`; fixed at begin, there is no live setter).
/// `false` with no session.
///
/// WHY: an engine begun with `SetLoop(true)` loops the whole source and never fires `ENDED`, while
/// one begun once fires `ENDED` and stops; `audio_engine::pinned_native_audio_end`
/// (`native_audio_pass_end`) must know which one it has — a pin that adopts a hover's looping
/// session under `End of File = Jump/Pause` reads the pass seam off the clock, and a session begun
/// once under `End of File = Loop` is restarted by the tick when `audio_ended` fires.
pub fn session_loops() -> bool {
    SESSION.with(|slot| slot.borrow().as_ref().is_some_and(|session| session.loop_))
}

/// Whether the running session's engine reports `IsPaused()`; `false` with no session.
///
/// WHY not `is_playing`: a paused session still exists, so `is_playing` returns true for a held
/// sound — asking it made a pause key re-pause a held sound forever and showed a pause glyph on
/// an idle card. Only the engine's own state answers this:
/// `pin_playback::toggle_pinned_audio`, `pin_lifecycle::pinned_audio_chrome`.
pub fn is_paused() -> bool {
    SESSION.with(|slot| {
        slot.borrow()
            .as_ref()
            .is_some_and(|session| unsafe { session.engine.IsPaused() }.as_bool())
    })
}

/// Whether a session has reached the end of its file: `ended` is set, OR not paused and
/// `at.zip(length)` has `at >= length` (engine clock at container length).
///
/// Pure over plain values (no `&Session`/thread-local borrow) so tests can call it; same shape
/// as `engine_is_failing`. Read by `audio_ended`.
pub(super) fn a_sound_that_has_played_to_its_end(
    ended: bool,
    paused: bool,
    at: Option<f64>,
    length: Option<f64>,
) -> bool {
    ended || (!paused && at.zip(length).is_some_and(|(at, length)| at >= length))
}

/// Whether the sound in the running session has reached the end of its file; `false` with no
/// session.
///
/// Only a non-looping session ever ends (a looping engine reports no `ENDED`). The engine's
/// `ENDED` flag wins where set; otherwise a non-paused clock at/past the container length
/// (`position` >= `duration`) counts as ended, covering engines that never report `ENDED`.
/// `position`/`duration` return `None` when the engine is not reporting, so an unknown length
/// never reads as ended.
///
/// Read by `audio_engine::native_audio_pass_end` (through `pinned_native_audio_end`): a session
/// begun with `SetLoop(true)` never ends this way, so `Jump`/`Pause` on it read the seam off the
/// clock (`native_sound_reached_the_seam`); a session begun once ends by this answer for
/// `Jump`/`Pause`, and for `Loop` it asks `PinPassEnd::Wrap` to begin the sound again.
pub fn audio_ended() -> bool {
    SESSION.with(|slot| {
        let slot = slot.borrow();
        let Some(session) = slot.as_ref() else {
            return false;
        };

        a_sound_that_has_played_to_its_end(
            session.ended.load(Ordering::Acquire),
            unsafe { session.engine.IsPaused() }.as_bool(),
            position(),
            duration(),
        )
    })
}

/// The path of a picture-only retry that has failed to draw: session exists, `video_only`,
/// `!drew`, not paused, and `began.elapsed() >= FIRST_FRAME_GIVE_UP`.
///
/// WHY: an ordinary pinned session deliberately has no time floor (`failing_before_a_frame`
/// waits for the engine's own error) because a cold read of a large film can take >3 s. A retry
/// already failed this file once: the session was rebuilt picture-only, and still drawing
/// nothing after `FIRST_FRAME_GIVE_UP` means this machine cannot draw it. The hover is bounded
/// anyway via `failing_path`'s floor; a pin asks this beside `failing_before_a_frame`
/// (`pin_lifecycle::pin_media_failed_before_a_frame`) so its wait is bounded only for a retry.
pub fn a_video_only_retry_failed() -> Option<PathBuf> {
    SESSION.with(|slot| {
        let slot = slot.borrow();
        let session = slot.as_ref()?;
        if !session.video_only || session.drew {
            return None;
        }
        if unsafe { session.engine.IsPaused() }.as_bool() {
            return None;
        }
        (session.began.elapsed() >= FIRST_FRAME_GIVE_UP).then(|| session.path.clone())
    })
}

/// The file the engine is failing at, if any: session has a surface, is not paused, and
/// `engine_is_failing` says so (no frame after `FIRST_FRAME_GIVE_UP`, or a refusal run reached
/// `TRANSFER_FAILURES_GIVE_UP`).
///
/// WHY: probes check the engine's parts (`can_play`: decoder + RGB32 converter), not the
/// engine's own pipeline; a file can pass both and never be drawn (e.g. H.264 in a chroma the
/// engine's pipeline lacks), leaving placeholder pixels on screen. Callers (`event_loop`) answer
/// it with `retry_video_only` where no fallback player exists, else with `mark_unplayable` so the
/// next route falls through to ffplay.
///
/// CONTRACT: only sessions with a surface (`bitmap.is_some()`); a sound is never asked. Paused
/// sessions are excluded (paused before the first frame is not a failure at the file).
pub fn failing_path() -> Option<PathBuf> {
    SESSION.with(|slot| {
        let slot = slot.borrow();
        let session = slot.as_ref()?;

        // Paused before the first frame is not a failure at the file.
        if unsafe { session.engine.IsPaused() }.as_bool() {
            return None;
        }

        (engine_is_failing(
            session.bitmap.is_some(),
            session.drew,
            session.transfer_failures,
            session.began.elapsed(),
        ))
        .then(|| session.path.clone())
    })
}

/// Whether a session with a surface is failing at its file: a refusal run reached
/// `TRANSFER_FAILURES_GIVE_UP` OR it never drew and `age >= FIRST_FRAME_GIVE_UP`.
///
/// Two fault roads in one condition, both ~3 s: an engine that will not draw this file and one
/// that will not give this session a frame. `drew` switches off the age branch: a session that
/// has drawn proves the pipeline works, so only a refusal run counts then (a bad sector later
/// is not "cannot draw this file").
///
/// Pure over four values rather than `&Session` so tests can call it (the third, `refusals`,
/// belongs to a tick, not to this function).
pub(super) fn engine_is_failing(surface: bool, drew: bool, refusals: u32, age: Duration) -> bool {
    surface && (a_run_of_refusals_is_a_failure(refusals) || (!drew && age >= FIRST_FRAME_GIVE_UP))
}

/// The path of a session the engine has reported an error for before drawing a frame: surface
/// present, `!drew`, `failed` flag set, not paused.
///
/// Reads `MF_MEDIA_ENGINE_EVENT_ERROR` raised into [`Notify`]: the engine admitting it cannot
/// play the file, acted on the tick it arrives. Callers ask this before `failing_path` so an
/// error does not wait out the 3 s floor (`event_loop`); a pin reads this beside
/// `a_video_only_retry_failed` (`pin_lifecycle::pin_media_failed_before_a_frame`).
///
/// WHY no time floor here: a pinned window is put up for the file and stands until replaced, and
/// a cold read of a large film can exceed 3 s before its first frame; expiring on a clock would
/// mark it unplayable over disk speed and flash a placeholder. The wait ends on the engine's own
/// error, the user closing the pin, or stepping to another file. (`failing_path` still carries
/// [`FIRST_FRAME_GIVE_UP`] for the hover and generic paths.)
///
/// Excludes: sessions that have drawn (`drew` — a later bad sector is not "cannot draw this
/// file", and `mark_unplayable` would record the probe's answer as wrong when it was right);
/// paused sessions (paused before the first frame is not a file failure); sounds (no surface,
/// never waiting for a frame).
pub fn failing_before_a_frame() -> Option<PathBuf> {
    SESSION.with(|slot| {
        let slot = slot.borrow();
        let session = slot.as_ref()?;

        // Paused before the first frame is not a failure at the file.
        if unsafe { session.engine.IsPaused() }.as_bool() {
            return None;
        }

        // No time floor: a pinned window waits on the engine's own error, not a clock (see doc).
        (session.bitmap.is_some() && !session.drew && session.failed.load(Ordering::Acquire))
            .then(|| session.path.clone())
    })
}

/// Record `path` as unplayable by the media engine (`PLAYABLE[head::key(path)] = false`) and stop
/// the running session if it is playing that path.
///
/// CONTRACT: keyed by path + file version (`head::key`), so the mark holds per version and a
/// rewritten file is probed again. Next `plays(path)` returns `false` ->
/// `video_hw::named_for_the_media_engine` fails -> `video_hw::resolve_video_engine` /
/// `video_route` falls through to the next installed candidate (ffplay where available; with no
/// fallback the file gets `VideoRoute::NoPreview`). Called by the hover and pin failure paths
/// (`event_loop`), not for audio (`audio_probe` is the audio gate instead).
///
/// WHY: `can_play` can accept a file the engine's pipeline then fails, so this learned answer
/// replaces the probe's in the same map the router already reads.
///
/// The session is stopped rather than left running: the engine is not going to draw the file,
/// and what the session holds is the file.
pub fn mark_unplayable(path: &Path) {
    let key = head::key(path);

    if let Ok(mut held) = PLAYABLE.lock() {
        held.insert(key, false);
    }

    if playing_path().as_deref() == Some(path) {
        stop();
    }
}

/// Engine playback clock in seconds (`GetCurrentTime`); `None` with no session or if the engine
/// reports a non-finite/negative time.
///
/// The engine's own clock, not a wall clock, so a card's playhead does not drift from the audio
/// being heard.
pub fn position() -> Option<f64> {
    SESSION.with(|slot| {
        let slot = slot.borrow();
        let session = slot.as_ref()?;

        let seconds = unsafe { session.engine.GetCurrentTime() };

        (seconds.is_finite() && seconds >= 0.0).then_some(seconds)
    })
}

/// Apply the session's queued seek as soon as the engine is ready (`Session::take_pending`);
/// no-op with no session.
///
/// Called each preview tick while a sound is on screen (`event_loop`; tick ~16 ms,
/// `FRAME_WAIT_MS`), not on the 4 Hz card repaint (`AUDIO_CARD_REPAINT`, 250 ms), so a deferred
/// start-position seek lands as soon as the header is read rather than after a quarter second of
/// file-beginning audio.
pub fn apply_seek() {
    SESSION.with(|slot| {
        if let Some(session) = slot.borrow_mut().as_mut() {
            session.take_pending();
        }
    });
}

/// Engine playback duration in seconds (`GetDuration`); `None` with no session or if
/// non-finite/<= 0.
///
/// Unknown until the engine has read the container header, so an early card paint has no total
/// to measure against; a later one does (`src/text/audio_preview/card.rs::Card`).
pub fn duration() -> Option<f64> {
    SESSION.with(|slot| {
        let slot = slot.borrow();
        let session = slot.as_ref()?;

        let seconds = unsafe { session.engine.GetDuration() };

        (seconds.is_finite() && seconds > 0.0).then_some(seconds)
    })
}

/// Uncached probe of whether the media engine can decode `path` as video: opened as a source
/// reader, must expose a video stream, and must accept RGB32 with
/// `MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING` (needs a decoder AND a converter).
///
/// The router asks the cached `plays(path)`; this is the probe behind it (re-exported only
/// under `#[cfg(test)]` in `src/readers/video_player.rs`). Same shape as `audio_probe` for
/// sounds (`src/readers/video_player/frame_copy.rs::audio_probe`). `false` means route to the
/// other player.
///
/// Deliberately does not test playback quality or decode a frame: runtime failures are handled
/// by `failing_path`/`failing_before_a_frame`/`mark_unplayable`, and decoding a frame per probe
/// would make every hover pay a decoder's work.
pub fn can_play(path: &Path) -> bool {
    if !codecs::mf_started() {
        return false;
    }

    let Some(byte_stream) = open_stream(path) else {
        return false;
    };

    // GOTCHA: without `MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING`, requesting RGB32 asks whether
    // the decoder itself outputs RGB32 (no H.264 decoder does), rejecting every video.
    let mut attributes: Option<IMFAttributes> = None;
    if unsafe { MFCreateAttributes(&mut attributes, 1) }.is_err() {
        return false;
    }
    let Some(attributes) = attributes else {
        return false;
    };
    if unsafe { attributes.SetUINT32(&MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING, 1) }.is_err() {
        return false;
    }

    let Ok(reader) =
        (unsafe { MFCreateSourceReaderFromByteStream(&byte_stream, Some(&attributes)) })
    else {
        return false;
    };

    // No video stream (a sound or other container) -> not a video.
    if unsafe { reader.GetNativeMediaType(MF_SOURCE_READER_FIRST_VIDEO_STREAM.0 as u32, 0) }
        .is_err()
    {
        return false;
    }

    let Ok(frames) = (unsafe { MFCreateMediaType() }) else {
        return false;
    };
    if unsafe { frames.SetGUID(&MF_MT_MAJOR_TYPE, &MFMediaType_Video) }.is_err() {
        return false;
    }
    if unsafe { frames.SetGUID(&MF_MT_SUBTYPE, &MFVideoFormat_RGB32) }.is_err() {
        return false;
    }

    // Decoder check: only a stream the reader will output as RGB32 frames has a decoder here.
    unsafe {
        reader.SetCurrentMediaType(MF_SOURCE_READER_FIRST_VIDEO_STREAM.0 as u32, None, &frames)
    }
    .is_ok()
}

/// Cached playability answer for `path`: `PLAYABLE[head::key(path)]`, computed by `can_play` on
/// miss; one answer per path + file version (rewritten files are re-probed).
///
/// Asked only after the name gate: `src/ui/preview_window/video_hw.rs::named_for_the_media_engine`
/// = name in the `[video]` list && `plays`. The router (`video_hw::resolve_video_engine` /
/// `video_route`) calls it only for Native candidates, so films routed to ffplay/mpv never open
/// the file here. Under default `Best`/`Hybrid` (no mpv) Native is tried first for a small
/// measured film; an explicit `Native` tries it for every film; with no ffplay/mpv it is the
/// only candidate. `mark_unplayable` writes `false` into the same map.
pub fn plays(path: &Path) -> bool {
    let key = head::key(path);

    if let Some(answer) = PLAYABLE
        .lock()
        .ok()
        .and_then(|mut held| held.get(&key).copied())
    {
        return answer;
    }

    let answer = can_play(path);

    if let Ok(mut held) = PLAYABLE.lock() {
        held.insert(key, answer);
    }

    answer
}

/// Per path+version `plays` answers; bounded LRU (`crate::cache::BoundedCache`,
/// `PLAYABLE_MAX_ENTRIES`).
static PLAYABLE: Lazy<Mutex<crate::cache::BoundedCache<head::Key, bool>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(PLAYABLE_MAX_ENTRIES)));

/// Clears `PLAYABLE` so the next film re-probes the engine; called on away flush
/// (`src/app/away_flush.rs::flush_the_caches`) and on resume from sleep
/// (`src/ui/preview_window/event_loop.rs`).
pub(crate) fn clear_playable() {
    if let Ok(mut held) = PLAYABLE.lock() {
        held.clear();
    }
}
const PLAYABLE_MAX_ENTRIES: usize = 512;

/// Copy the engine's current frame into `pixels` (BGRA, top-down, 4 bytes/pixel, surface size)
/// and return `(width, height)`; `None` when there is nothing new to paint.
///
/// `None` covers all non-`Drawn` `Take` variants (`Nothing`, `Refused`, `Failed`): caller must
/// leave `pixels` and the compositor untouched. `Nothing` includes a repeat of the frame already
/// on screen (`super::session::is_a_new_frame`), not-ready, no first-frame report and ended;
/// `Refused`/`Failed` are the fault answers — ask `failing_path`/`failing_before_a_frame` and
/// `is_playing` (see `Session::refused`). Caller-owned buffer is reused to avoid a frame-sized
/// allocation per tick.
pub fn copy_frame_into(pixels: &mut Vec<u8>) -> Option<(u32, u32)> {
    SESSION.with(|slot| {
        let mut slot = slot.borrow_mut();
        let session = slot.as_mut()?;

        match session.copy_into(pixels) {
            Take::Drawn(size) => Some(size),
            Take::Nothing | Take::Refused | Take::Failed => None,
        }
    })
}

/// Stop the running session and drop it: engine shut down (`Session::shut_down`), then fields
/// dropped `engine` before `byte_stream`. No-op with no session; nothing external to wait for.
pub fn stop() {
    SESSION.with(|slot| {
        if let Some(mut session) = slot.borrow_mut().take() {
            session.shut_down();
            // Drop order: `Session::engine` is declared before `byte_stream`, so the player is
            // released before the stream it reads from.
        }
    });
}
