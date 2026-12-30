//! One playing file (video or sound): the media engine instance, its frame surface, the seek
//! still owed, and the single place a frame is requested (`Session::copy_into`).
//! XREF: module overview in `src/readers/video_player.rs`.

use super::frame_copy::{copy_locked, open_stream, resample_locked, surface};
use super::playback::{
    a_run_of_refusals_is_a_failure, scales_here, source_rect, Notify, Picture, BORDER, SEEK_GIVE_UP,
};
use crate::paths::plain_path;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Arc;
use std::time::Instant;
use windows::core::{IUnknown, Interface, BSTR};
use windows::Win32::Foundation::RECT;
use windows::Win32::Graphics::Imaging::IWICBitmap;
use windows::Win32::Media::MediaFoundation::{
    CLSID_MFMediaEngineClassFactory, IMFAttributes, IMFByteStream, IMFMediaEngine,
    IMFMediaEngineClassFactory, IMFMediaEngineEx, MFCreateAttributes, MFMediaType_Audio,
    MFVideoFormat_ARGB32, MFVideoNormalizedRect, MF_MEDIA_ENGINE_CALLBACK,
    MF_MEDIA_ENGINE_CONTINUE_ON_CODEC_ERROR, MF_MEDIA_ENGINE_READY_HAVE_CURRENT_DATA,
    MF_MEDIA_ENGINE_READY_HAVE_METADATA, MF_MEDIA_ENGINE_VIDEO_OUTPUT_FORMAT, MF_MT_MAJOR_TYPE,
};
use windows::Win32::System::Com::{CoCreateInstance, CLSCTX_INPROC_SERVER};

/// One playing file: `IMFMediaEngine` in frame-server mode, its delivery surface (video only),
/// and per-session state. Created by `Session::begin`; owned by the thread-local `SESSION` in
/// `src/readers/video_player/playback.rs`.
pub(super) struct Session {
    /// Frame-server engine. Must be declared before `byte_stream` so fields drop (and release
    /// the engine) before the stream it reads from; `shut_down` runs in `Drop`.
    pub(super) engine: IMFMediaEngine,
    /// Stream handed to the engine; kept alive until drop so the engine never reads a freed
    /// source. Held only for drop order (declared after `engine` so the engine drops first; see
    /// `src/readers/video_player/playback.rs::stop`) and never read — `#[allow(dead_code)]`.
    #[allow(dead_code)]
    pub(super) byte_stream: IMFByteStream,
    /// Delivery surface for video frames; `None` for a sound (no frames, no box).
    pub(super) bitmap: Option<IWICBitmap>,
    /// Preview box size = size of the BGRA frame handed to the caller (`Take::Drawn`). The
    /// engine delivers at this size only when `scaled == false`; when `scaled`, `picture` is the
    /// delivery size and `resample_locked` scales into this box.
    pub(super) width: u32,
    pub(super) height: u32,
    /// Displayed picture shape at 100% (`Picture::width/height` = picture/crop dims corrected
    /// by pixel aspect, see `src/readers/video_player/playback.rs::displayed_shape`), NOT raw
    /// frame pixel dims. Surface and engine delivery size when `scaled`.
    pub(super) picture: (u32, u32),
    /// Crop handed in with `Picture`, kept so
    /// `src/readers/video_player/playback.rs::retry_video_only` can rebuild it.
    pub(super) crop: Option<super::playback::Crop>,
    /// Engine loop flag passed to `SetLoop`; kept for
    /// `src/readers/video_player/playback.rs::retry_video_only`.
    pub(super) loop_: bool,
    /// True once rebuilt by `src/readers/video_player/playback.rs::retry_video_only` (audio
    /// streams deselected, muted, `MF_MEDIA_ENGINE_CONTINUE_ON_CODEC_ERROR` set); blocks a second
    /// retry and gates `src/readers/video_player/playback.rs::a_video_only_retry_failed`.
    pub(super) video_only: bool,
    /// True when this side scales the picture into the box
    /// (`src/readers/video_player/playback.rs::scales_here(picture, box)`) instead of the
    /// engine; recomputed by `src/readers/video_player/playback.rs::resize`; costs written on
    /// `src/readers/video_player/playback.rs::play`.
    pub(super) scaled: bool,
    /// Two-row cache for `scale_rows` (source rows interpolated across to box width); starts
    /// empty, reused across frames, not cleared when `scaled` turns false on resize (unused).
    rows: [Vec<u8>; 2],
    /// Normalized source rect for `TransferVideoFrame` from
    /// `src/readers/video_player/playback.rs::source_rect(crop)`; `None` = whole frame (no crop,
    /// degenerate crop, or sound). UNIT: fraction of the raw frame; the destination surface is
    /// the displayed shape.
    source: Option<MFVideoNormalizedRect>,
    /// Playing file path (compared by `src/readers/video_player/playback.rs::playing_path` /
    /// `mark_unplayable`).
    pub(super) path: PathBuf,
    /// Shared with `Notify`: set on `MF_MEDIA_ENGINE_EVENT_ERROR` or by `Session::refused` when
    /// the refusal run reaches `TRANSFER_FAILURES_GIVE_UP`; read by `copy_into` (`Take::Failed`),
    /// `src/readers/video_player/playback.rs::is_playing` and
    /// `src/readers/video_player/playback.rs::failing_before_a_frame`.
    pub(super) failed: Arc<AtomicBool>,
    /// Shared with `Notify`: set on `MF_MEDIA_ENGINE_EVENT_FIRSTFRAMEREADY` (engine decoded and
    /// delivered a frame). Gate in `copy_into`: until set, no tick, transfer or caller-pixel
    /// write — an undrawn surface is all zeros, so a transfer would hand back black. Distinct
    /// from `drew`, which is set after a successful engine `TransferVideoFrame`.
    first_frame: Arc<AtomicBool>,
    /// Shared with `Notify`: set on `MF_MEDIA_ENGINE_EVENT_ENDED` (engine fires it only when not
    /// looping). While set, `copy_into` returns `Take::Nothing` without asking for a frame so the
    /// last drawn frame stays visible; `Session::seek` clears it. Consumers:
    /// `src/readers/video_player/playback.rs::audio_ended` and `copy_into`.
    pub(super) ended: Arc<AtomicBool>,
    /// True once an engine `TransferVideoFrame` succeeded at least once this session; never
    /// cleared. Distinguishes "engine cannot draw this file"
    /// (`src/readers/video_player/playback.rs::engine_is_failing` requires `!drew` and age >=
    /// `FIRST_FRAME_GIVE_UP`) from a failure after playback started;
    /// `src/readers/video_player/playback.rs::failing_before_a_frame` and
    /// `src/readers/video_player/playback.rs::a_video_only_retry_failed` also require `!drew`.
    /// Set after transfer success and before the copy in `copy_into`.
    pub(super) drew: bool,
    /// Consecutive refused transfers; reset to 0 on a successful `TransferVideoFrame`.
    /// `Session::refused` saturating-adds; reaching
    /// `src/readers/video_player/playback.rs::TRANSFER_FAILURES_GIVE_UP` (188 ticks ≈ 3 s at
    /// 60 Hz) sets `failed` and returns `Take::Failed`.
    /// WHY: distinguishes "no frame offered" (`Take::Nothing`, ordinary) from "engine keeps
    /// refusing transfers", which otherwise looks identical outside.
    pub(super) transfer_failures: u32,
    /// Presentation time (100 ns units, from `OnVideoStreamTick`) of the last transferred
    /// frame, used by `is_a_new_frame` to skip duplicates; `None` = next frame is owed whatever
    /// the engine reports. Set to `None` on begin, an applied seek (`take_pending`),
    /// `src/readers/video_player/playback.rs::resize` and
    /// `src/readers/video_player/playback.rs::set_paused`. NOTE: set to `Some(pts)` before the
    /// copy in `copy_into`, so a failed copy is not retried for the same `pts`.
    pub(super) drawn: Option<i64>,
    /// Pending seek target in seconds (`None` = none). Set by `Session::seek` (called from
    /// `Session::begin` for the start offset and from `src/readers/video_player/playback.rs::seek`
    /// for transport seeks).
    /// GOTCHA: `Load` returns before the header is read, so the seek waits for
    /// `MF_MEDIA_ENGINE_READY_HAVE_METADATA` and is retried by
    /// `src/readers/video_player/playback.rs::apply_seek` each tick, dropped after `SEEK_GIVE_UP`
    /// of session age.
    pending_seek: Option<f64>,
    /// Session start instant. Bounds: pending-seek wait (`SEEK_GIVE_UP`, session age not seek
    /// age), first-frame give-up (`FIRST_FRAME_GIVE_UP` in
    /// `src/readers/video_player/playback.rs::engine_is_failing`), and
    /// `src/readers/video_player/playback.rs::a_video_only_retry_failed`.
    pub(super) began: Instant,
    /// Set by `shut_down` so `engine.Shutdown()` runs at most once (`Drop`, `retry_video_only`).
    shut_down: bool,
}

/// Whether media-engine stream `index` is audio: `GetStreamAttribute(index, MF_MT_MAJOR_TYPE)`
/// yields a `VT_CLSID` `PROPVARIANT` whose GUID equals `MFMediaType_Audio`.
/// CONTRACT: any error, non-`VT_CLSID` vt, or null `puuid` -> false.
fn stream_is_audio(engine_ex: &IMFMediaEngineEx, index: u32) -> bool {
    // UNIT: VARENUM value for `VT_CLSID`.
    const VT_CLSID: u16 = 72;

    let Ok(value) = (unsafe { engine_ex.GetStreamAttribute(index, &MF_MT_MAJOR_TYPE) }) else {
        return false;
    };
    let raw = value.as_raw();
    if unsafe { raw.Anonymous.Anonymous.vt } != VT_CLSID {
        return false;
    }
    let guid = unsafe { raw.Anonymous.Anonymous.Anonymous.puuid };
    if guid.is_null() {
        return false;
    }
    let guid = unsafe { *guid };
    let audio = MFMediaType_Audio;
    (guid.data1, guid.data2, guid.data3, guid.data4)
        == (audio.data1, audio.data2, audio.data3, audio.data4)
}

/// Best-effort: deselect every audio stream in the media engine's stream table.
/// ORDER/GOTCHA: `Load` is async; polls `GetNumberOfStreams` up to 20 × 2 ms (40 ms) for a
/// non-empty table, calls `SetStreamSelection(index, false)` for audio streams and one
/// `ApplyStreamSelections`. Only called on the `video_only` retry, between `Load` and `Play`
/// (`Session::begin`). A stream still absent is covered by
/// `MF_MEDIA_ENGINE_CONTINUE_ON_CODEC_ERROR`; deselection keeps a present audio decoder from
/// being opened for a codec that already cost the preview one failed session.
fn deselect_audio_streams(engine_ex: &IMFMediaEngineEx) {
    let mut count = 0;
    for _ in 0..20 {
        count = unsafe { engine_ex.GetNumberOfStreams() }.unwrap_or(0);
        if count > 0 {
            break;
        }
        std::thread::sleep(std::time::Duration::from_millis(2));
    }
    if count == 0 {
        return;
    }

    let mut deselected = false;
    for index in 0..count {
        if stream_is_audio(engine_ex, index)
            && unsafe { engine_ex.SetStreamSelection(index, false) }.is_ok()
        {
            deselected = true;
        }
    }
    if deselected {
        let _ = unsafe { engine_ex.ApplyStreamSelections() };
    }
}

impl Session {
    pub(super) fn begin(
        path: &Path,
        surface_size: Option<(u32, u32)>,
        picture: Picture,
        volume: u32,
        start: f64,
        loop_: bool,
        video_only: bool,
    ) -> Option<Self> {
        let byte_stream = open_stream(path)?;

        // Video gets its own delivery surface; a sound gets `bitmap = None`, no video output
        // format, and no playback window/visual.
        let (bitmap, width, height, scaled) = match surface_size {
            Some((width, height)) => {
                // `scales_here` settles scaling once per begin: surface is `picture` (this side
                // scales via `resample_locked`) or the box (engine scales, `copy_locked`).
                // `src/readers/video_player/playback.rs::resize` recomputes and may rebuild the surface.
                let scaled = scales_here((picture.width, picture.height), width, height);
                let (surface_width, surface_height) = if scaled {
                    (picture.width, picture.height)
                } else {
                    (width, height)
                };

                (
                    Some(surface(surface_width, surface_height)?),
                    width,
                    height,
                    scaled,
                )
            }
            None => (None, 0, 0, false),
        };

        // Settled once per session: normalized source rect from
        // `src/readers/video_player/playback.rs::source_rect(crop)`, else `None` (whole frame).
        // UNIT: fraction of the raw frame; destination surface is the displayed shape (pixel
        // aspect applied, `src/readers/video_player/playback.rs::displayed_shape`).
        let source = picture.crop.and_then(source_rect);

        let failed = Arc::new(AtomicBool::new(false));
        let first_frame = Arc::new(AtomicBool::new(false));
        let ended = Arc::new(AtomicBool::new(false));

        let mut attributes: Option<IMFAttributes> = None;
        unsafe { MFCreateAttributes(&mut attributes, 3) }.ok()?;
        let attributes = attributes?;

        let notify: IUnknown = Notify {
            failed: Arc::clone(&failed),
            first_frame: Arc::clone(&first_frame),
            ended: Arc::clone(&ended),
        }
        .into();
        unsafe { attributes.SetUnknown(&MF_MEDIA_ENGINE_CALLBACK, &notify) }.ok()?;

        // GOTCHA: the engine fails the whole film when one track's decoder is missing (no
        // AC-3/E-AC-3 decoder on Windows 11 24H2+ is the common case, see
        // `src/readers/video_player/playback.rs::retry_video_only`). With this attribute it
        // reports STREAMRENDERINGERROR and keeps drawing streams it can decode (video plays
        // silently).
        if video_only {
            unsafe { attributes.SetUINT32(&MF_MEDIA_ENGINE_CONTINUE_ON_CODEC_ERROR, 1) }.ok()?;
        }

        // GOTCHA: `MFVideoFormat_ARGB32` = D3D `A8R8G8B8` = byte order B,G,R,A in memory,
        // matching the `GUID_WICPixelFormat32bppBGRA` WIC bitmap
        // (`src/readers/video_player/frame_copy.rs::surface`). Set only when a surface exists
        // (not for a sound).
        if bitmap.is_some() {
            unsafe {
                attributes.SetGUID(&MF_MEDIA_ENGINE_VIDEO_OUTPUT_FORMAT, &MFVideoFormat_ARGB32)
            }
            .ok()?;
        }

        let factory: IMFMediaEngineClassFactory = unsafe {
            CoCreateInstance(&CLSID_MFMediaEngineClassFactory, None, CLSCTX_INPROC_SERVER)
        }
        .ok()?;

        // Flags 0, no playback window/visual: frame-server mode delivers frames to this side
        // through `TransferVideoFrame` and still renders audio itself.
        let engine: IMFMediaEngine = unsafe { factory.CreateInstance(0, &attributes) }.ok()?;
        let engine_ex: IMFMediaEngineEx = engine.cast().ok()?;

        // GOTCHA: pass the file as a byte stream, and pass `plain_path(path)` (verbatim `\\?\`
        // prefix stripped) as the URL to `SetSourceFromByteStream`. The engine resolves this
        // URL; handed the verbatim form, resolution fails after `Play` has already returned
        // (the error arrives on the notify callback), leaving a sound with a frozen clock and no
        // clue why. The stream itself is still opened on the path as given (verbatim prefix
        // included) by `src/readers/video_player/frame_copy.rs::open_stream` (long/odd paths
        // open; nothing parses that name).
        let url = BSTR::from(plain_path(path).as_str());
        unsafe { engine_ex.SetSourceFromByteStream(&byte_stream, &url) }.ok()?;

        unsafe { engine.SetLoop(loop_) }.ok()?;

        // WHY: `DEFAULT_VIDEO_VOLUME` is 0; `SetMuted(true)` instead of `SetVolume(0.0)` lets
        // the engine omit the audio path. mpv gets `--aid=no` at 0
        // (`src/ui/preview_window/video_launch.rs::launched_without_audio`); ffplay keeps its
        // track at mixer level 0 (`src/ui/preview_window/video_launch.rs::AudioForm`).
        // `video_only` retry is always muted.
        if volume == 0 || video_only {
            let _ = unsafe { engine.SetMuted(true) };
        } else {
            let _ = unsafe { engine.SetVolume(f64::from(volume) / 100.0) };
        }

        unsafe { engine.Load() }.ok()?;
        if video_only {
            deselect_audio_streams(&engine_ex);
        }
        unsafe { engine.Play() }.ok()?;

        let mut session = Self {
            engine,
            byte_stream,
            bitmap,
            width,
            height,
            picture: (picture.width, picture.height),
            crop: picture.crop,
            loop_,
            video_only,
            scaled,
            rows: [Vec::new(), Vec::new()],
            source,
            path: path.to_path_buf(),
            failed,
            first_frame,
            ended,
            drew: false,
            transfer_failures: 0,
            // First frame of a session is always owed (`drawn = None`; see `is_a_new_frame`).
            drawn: None,
            pending_seek: None,
            began: Instant::now(),
            shut_down: false,
        };

        // Apply start offset (`0.0` for videos) now if metadata is ready; otherwise `seek`
        // stores it in `pending_seek` for the first tick after header load (see `take_pending`).
        // Also clears `ended`.
        session.seek(start);

        Some(session)
    }

    /// Request playback at `seconds` seconds into the file (start offset or transport seek).
    /// CONTRACT: non-finite ignored; negative clamped to 0; `0.0` is a real target (bar left
    /// edge). Clears `ended` immediately, stores `pending_seek`, calls `take_pending` (applies
    /// now if metadata is ready and clears `drawn`).
    pub(super) fn seek(&mut self, seconds: f64) {
        if !seconds.is_finite() {
            return;
        }

        // INVARIANT: seek clears `ended` before the target lands, else `copy_into` keeps
        // returning `Take::Nothing` and a replay after pass end freezes on the last frame.
        self.ended.store(false, Ordering::Release);

        self.pending_seek = Some(seconds.max(0.0));
        self.take_pending();
    }

    /// Apply the owed seek once the engine can accept it.
    /// ORDER: requires `GetReadyState() >= MF_MEDIA_ENGINE_READY_HAVE_METADATA`; gives up
    /// (clears `pending_seek`) when `began.elapsed() >= SEEK_GIVE_UP`. With a known finite
    /// duration, drops the seek if `target >= duration` (remembered position past a shortened
    /// file, see `src/readers/audio_seek.rs::planned`); else `SetCurrentTime(target)`, clears
    /// `pending_seek`, sets `drawn = None`.
    /// CONTRACT: seek is issued once, never verified (non-seekable source / unknown length just
    /// play on from where they are).
    pub(super) fn take_pending(&mut self) {
        let Some(target) = self.pending_seek else {
            return;
        };

        // GOTCHA: bound is session age (`began`), not seek age: a stalled engine that never
        // reads a header gives up `SEEK_GIVE_UP` after begin; a late seek on an already-loaded
        // session passes immediately because ready state is already >= `HAVE_METADATA`.
        if unsafe { self.engine.GetReadyState() } < MF_MEDIA_ENGINE_READY_HAVE_METADATA.0 as u16 {
            if self.began.elapsed() >= SEEK_GIVE_UP {
                self.pending_seek = None;
            }
            return;
        }

        let duration = unsafe { self.engine.GetDuration() };
        if duration.is_finite() && duration > 0.0 && target >= duration {
            self.pending_seek = None;
            return;
        }

        let _ = unsafe { self.engine.SetCurrentTime(target) };
        self.pending_seek = None;

        // INVARIANT: `drawn = None` forces the next frame to be taken even if the engine
        // reports the same time back (whole-second cut, bar dragged back to the same spot).
        self.drawn = None;
    }

    /// Take one frame for this tick: the only caller of `OnVideoStreamTick`/`TransferVideoFrame`.
    /// ORDER: surface exists -> `failed` -> `ended` -> ready state >= `HAVE_CURRENT_DATA` ->
    /// `first_frame` -> `OnVideoStreamTick` -> `is_a_new_frame(drawn, pts)` -> `TransferVideoFrame`
    /// (`refused()` on error) -> `transfer_failures = 0`, set `drew`/`drawn` -> `resample_locked`
    /// (scaled) or `copy_locked` (engine-scaled).
    /// CONTRACT: `Take::Drawn((width, height))` only after a fresh frame was transferred and
    /// copied; `Take::Nothing` for sound/no new frame/not ready/ended/copy failure;
    /// `Take::Refused`/`Take::Failed` for engine transfer refusal (`refused` counts the run).
    pub(super) fn copy_into(&mut self, pixels: &mut Vec<u8>) -> Take {
        // Sound session: no surface, no frames ever taken (card is driven by engine clock).
        let Some(bitmap) = self.bitmap.as_ref() else {
            return Take::Nothing;
        };

        if self.failed.load(Ordering::Acquire) {
            return Take::Failed;
        }

        // INVARIANT: never ask for a frame after ENDED — an engine with nothing queued refuses
        // the transfer, and the refusal run would mark a finished pinned film as unplayable and
        // take down its window (`src/ui/preview_window/pin_lifecycle.rs::pin_media_is_alive`,
        // `src/ui/preview_window/pin_playback.rs::pin_is_playing`). The last drawn frame stays
        // on screen; pinned pass ends are handled earlier by
        // `src/ui/preview_window/video_retire.rs::answer_native_pass_end`. `seek()` clears `ended`.
        if self.ended.load(Ordering::Acquire) {
            return Take::Nothing;
        }

        // GOTCHA: `OnVideoStreamTick` can report a frame due before one is queued;
        // `TransferVideoFrame` in that window fails (video never starts; seen with `.mp4`). Require
        // `HAVE_CURRENT_DATA`.
        if unsafe { self.engine.GetReadyState() } < MF_MEDIA_ENGINE_READY_HAVE_CURRENT_DATA.0 as u16
        {
            return Take::Nothing;
        }

        // GOTCHA: `HAVE_CURRENT_DATA` only means queued for the stream, before any pixel is
        // drawn; the surface is zeros until FIRSTFRAMEREADY and an early transfer returns black.
        // Until `first_frame`, do not tick, transfer, or touch caller pixels.
        if !self.first_frame.load(Ordering::Acquire) {
            return Take::Nothing;
        }

        // `OnVideoStreamTick` returns the offered frame's presentation time (100 ns) in `Ok`;
        // `Err` -> `Take::Nothing`. Whether a frame is actually new is decided by
        // `is_a_new_frame` below (same time = same picture; the engine re-offers a frame over
        // several ticks whenever the display tick outruns the film).
        let pts = match unsafe { self.engine.OnVideoStreamTick() } {
            Ok(pts) => pts,
            Err(_) => return Take::Nothing,
        };

        // Dedup: same pts = same picture, skip re-transfer/copy (a 4K frame is ~33 MB of
        // traffic); frame identity is presentation time (see `is_a_new_frame`).
        if !is_a_new_frame(self.drawn, pts) {
            return Take::Nothing;
        }

        // Delivery rect: `picture` (displayed shape) when this side scales (then
        // `resample_locked` expands it to the box), else the box (engine scales; `copy_locked`
        // copies 1:1).
        let (delivered_width, delivered_height) = if self.scaled {
            self.picture
        } else {
            (self.width, self.height)
        };

        let rect = RECT {
            left: 0,
            top: 0,
            right: delivered_width as i32,
            bottom: delivered_height as i32,
        };
        // `IWICBitmap` -> `IUnknown` identity cast for `TransferVideoFrame`'s destination. Cannot
        // fail for a live bitmap, but counted as a refusal rather than silently returning: a
        // frozen preview that reports nothing is the failure this side exists to avoid; the
        // refusal run bounds the cost.
        let Ok(destination) = bitmap.cast::<IUnknown>() else {
            return self.refused();
        };

        // Draw the source rect (probe crop or whole frame) into `rect` (whole surface) with
        // `BORDER` (opaque black, `src/readers/video_player/playback.rs::BORDER`) filling any
        // part of the box not covered when aspect differs (resized pin window; an ordinary
        // preview fills its edges). Passing the crop avoids black bars on the sides the file's
        // own bars do not cover.
        if unsafe {
            self.engine.TransferVideoFrame(
                &destination,
                self.source.as_ref().map(std::ptr::from_ref),
                &rect,
                Some(&BORDER),
            )
        }
        .is_err()
        {
            return self.refused();
        }

        // Successful transfer ends any refusal run.
        self.transfer_failures = 0;

        // ORDER: set `drew`/`drawn` only after the transfer succeeded (a failed transfer leaves
        // the surface unchanged, so this frame was never shown). `drew` is sticky; `drawn` is
        // set before the copy below, so a failed copy is not retried for the same `pts`.
        self.drew = true;
        self.drawn = Some(pts);

        let copied = if self.scaled {
            resample_locked(
                bitmap,
                pixels,
                self.picture,
                (self.width, self.height),
                &mut self.rows,
            )
        } else {
            copy_locked(bitmap, pixels, self.width, self.height)
        };

        // Copy failure (lock/overflow/short surface) is `Take::Nothing`, not an engine refusal:
        // frame was transferred but caller not shown it; the same `pts` is skipped next tick.
        // Does not touch `transfer_failures` or `failed`.
        if copied {
            Take::Drawn((self.width, self.height))
        } else {
            Take::Nothing
        }
    }

    /// Count a refused transfer into `transfer_failures`; once the run reaches
    /// `src/readers/video_player/playback.rs::TRANSFER_FAILURES_GIVE_UP`
    /// (`a_run_of_refusals_is_a_failure`), set shared `failed` and return `Take::Failed`;
    /// otherwise `Take::Refused`.
    /// WHY: sets the same shared failure flag as `MF_MEDIA_ENGINE_EVENT_ERROR` so callers see
    /// the flag identically: `src/readers/video_player/playback.rs::is_playing` returns false,
    /// `copy_into` returns `Take::Failed`,
    /// `src/readers/video_player/playback.rs::failing_before_a_frame` reports it when `!drew`;
    /// `src/readers/video_player/playback.rs::engine_is_failing`/`failing_path` independently
    /// read the refusal run. Makes a stuck pipeline surface as unplayable (~3 s) instead of a
    /// frozen preview.
    pub(super) fn refused(&mut self) -> Take {
        self.transfer_failures = self.transfer_failures.saturating_add(1);

        if a_run_of_refusals_is_a_failure(self.transfer_failures) {
            self.failed.store(true, Ordering::Release);

            return Take::Failed;
        }

        Take::Refused
    }

    /// Shut the engine down at most once (guarded by `shut_down`); releases decoder/surface.
    pub(super) fn shut_down(&mut self) {
        if !self.shut_down {
            self.shut_down = true;
            let _ = unsafe { self.engine.Shutdown() };
        }
    }
}

impl Drop for Session {
    fn drop(&mut self) {
        self.shut_down();
    }
}

/// Result of one `Session::copy_into` tick.
/// `src/readers/video_player/playback.rs::copy_frame_into` flattens the three non-frame variants
/// to `None`, while `src/readers/video_player/playback.rs::failing_path` asks about the fault
/// separately; keeping the variants apart here is what lets the session count refusals and
/// remember failure.
pub(super) enum Take {
    /// A fresh frame was transferred and copied into the caller's buffer, at this `(width, height)`
    /// (the preview box).
    Drawn((u32, u32)),
    /// No frame this tick: sound session, not ready, no new frame (`is_a_new_frame`), ended pass,
    /// or copy failure. Ordinary answer whenever the display tick outruns the film; `is_a_new_frame`
    /// relies on telling it apart from a new frame.
    Nothing,
    /// Engine refused the transfer this tick (this side's/pipeline fault); counted by `refused`
    /// into a run that becomes `Failed` at the bound.
    Refused,
    /// Session failed (engine error event or refusal run reached bound); `failed` makes every
    /// later `copy_into` return this.
    Failed,
}

/// Whether the frame the engine offers at `pts` differs from the last transferred frame
/// (`drawn == None` -> always true: next frame is owed).
/// WHY: the preview tick is a vertical blank (60 Hz regardless of film fps), so the engine
/// re-offers the same frame over several ticks; re-transferring/copying/compositing it (a 4K
/// frame is ~33 MB) is the largest cost in the loop. Presentation time is frame identity.
/// UNIT: `drawn`/`pts` in 100 ns ticks from `OnVideoStreamTick`.
/// `drawn = None` callers (next frame owed even if `pts` equals the old time): `begin`, applied
/// seek in `take_pending`, `src/readers/video_player/playback.rs::resize`,
/// `src/readers/video_player/playback.rs::set_paused` — clearing it on a seek is what makes a
/// bar dragged back to the same spot draw again even when `pts` repeats.
pub(super) fn is_a_new_frame(drawn: Option<i64>, pts: i64) -> bool {
    drawn != Some(pts)
}
