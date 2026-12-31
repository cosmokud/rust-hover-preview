//! Windows Media Foundation media-engine playback for the native video and audio paths:
//! frame-server `IMFMediaEngine` sessions, the file-level probes (`header`, `plays`,
//! `audio_probe`), and why decoding stays in software.
//!
//! Routing (`src/ui/preview_window/video_hw.rs::resolve_video_engine` and `video_route`): the
//! engine plays a video only when the route picks `VideoRoute::MediaEngine`. `VideoEngine::Best`
//! (default, `src/config/config/defaults.rs::DEFAULT_VIDEO_ENGINE`) prefers mpv where installed;
//! otherwise, and for `Hybrid`, the size rule picks `Native` for a measured film `<=`
//! `VIDEO_FFMPEG_ABOVE_PIXELS` (3,200,000 px) and `ffplay` for a larger or unmeasured film. An
//! explicit `Native` asks the engine first (with fallback on it falls through to `Ffmpeg` only,
//! never mpv). Native is gated on the name being in `[video]` AND `plays(path)`
//! (`video_hw::named_for_the_media_engine`). A sound has no mpv route:
//! `src/readers/audio_track.rs::Player` is `Native` where MF decoders reach the format, else
//! `Ffmpeg` (probed by `src/readers/video_player/frame_copy.rs::audio_probe` vs
//! `src/ui/preview_window/audio_engine.rs::ffprobe_audio_track`).
//!
//! The engine runs in frame-server mode (no playback window/visual: `factory.CreateInstance(0, ..)`
//! in `src/readers/video_player/session.rs::Session::begin`): it decodes, paces itself, plays
//! audio and loops. This side calls `OnVideoStreamTick` once per preview tick
//! (`src/ui/preview_window/tick.rs::FRAME_WAIT_MS` = 16 ms) and takes a due frame with
//! `TransferVideoFrame` into a WIC bitmap of its own, from the crop the probe settled on when
//! there is one (`Crop`). Frames are composited into this app's own window like any other
//! preview, so no second window or process exists and none of the external-player window
//! machinery is needed (style monitor, topmost re-assertion, `VIDEO_PID`, job object;
//! `src/ui/preview_window/video_playback.rs`, `src/app/engine_processes.rs`).
//!
//! What that buys over an external player: a real position (`position`, the engine's own clock)
//! and a real pause (`set_paused`) instead of a launch clock and a killed process; what it costs
//! is one copy per frame. GOTCHA: frame-server mode returns video frames only — no subtitles.
//! `ffplay` draws them through `-vf subtitles=<file>`
//! (`src/ui/preview_window/video_launch.rs::subtitle_filter`), mpv via `--sid`/`--sub-auto`; a
//! natively shown film has none.
//!
//! The engine decides which files it can play: whatever MF decoders are registered on the machine
//! (Windows inbox + Store codec extensions). The tray's Components -> Video rows answer it
//! (`src/formats/codecs.rs::video`).
//!
//! # Decoding is software: do NOT attach a DXGI device manager
//!
//! GOTCHA: `MF_MEDIA_ENGINE_DXGI_MANAGER` cannot enable hardware decode here (no hardware HEVC
//! decoder is registered, so there is nothing to select) and breaks frame delivery:
//! - a WIC bitmap destination answers the *first* `TransferVideoFrame` (the frame decoded before
//!   the DXGI pipeline is up) and then `E_NOINTERFACE` (`0x80004002`) on every later one, for
//!   every output format tried (`ARGB32`, `RGB32`, `NV12`, unset);
//! - an `MFCreateDXGISurfaceBuffer` destination over a D3D11 texture is refused from the first
//!   transfer (plain `D3D11_USAGE_DEFAULT`, render-target bound, `IDXGIDevice::CreateSurface`,
//!   box and picture sizes, all four formats).
//!
//! Measured trap: attaching a manager on a 144 fps 1440p HEVC file over 8 s cut CPU from 44.02 s
//! to 0.11 s because the engine was decoding nothing (every transfer failed); without a manager
//! the per-frame cost is identical. So attaching one is not a slower preview: one frame, then
//! refusals until `TRANSFER_FAILURES_GIVE_UP` (`src/readers/video_player/playback.rs`, 188 ticks
//! ~= 3 s), then the failure is handed to ffplay where available, else `retry_video_only` rebuilds
//! the session as picture-only and silent (`src/ui/preview_window/event_loop.rs`). This freeze
//! used to be invisible: every call reports OK while the last frame stays on screen; see
//! `failing_path`.
//!
//! Rejected: `IMFMediaEngineEx::EnableWindowlessSwapchainMode` + `GetVideoSwapchainHandle` +
//! `IDXGIFactoryMedia::CreateSwapChainForCompositionSurfaceHandle` + staging copy (no
//! `TransferVideoFrame`). Every call returns `S_OK`, but `Map` on the staging copy gives row
//! pitch 0 and no address: the engine only renders into a chain something composites (presenting
//! the chain by hand deadlocks the session on the second read), so the path needs a
//! DirectComposition visual / the app's own window. Quirks found along the way:
//! - `DXGI_SWAP_CHAIN_DESC1` / `D3D11_TEXTURE2D_DESC` built with `..Default::default()` leave
//!   `SampleDesc.Count == 0`; composition swap chains are refused `DXGI_ERROR_INVALID_CALL` and
//!   the staging texture `E_INVALIDARG` until `Count = 1` (C++ samples leave 0 and get away with
//!   it, which made this read as an MF bug).
//! - `IMFDXGIDeviceManager` has no `SetDevice`: bind via `ResetDevice` with the engine's own
//!   device (a staging copy on another device's context cannot copy that buffer).
//! - `EnableWindowlessSwapchainMode` / `GetVideoSwapchainHandle` must be called after `Play`, and
//!   the handle polled: before `Play` the first is a no-op and the second returns null; asking
//!   late gives `DXGI_ERROR_ALREADY_EXISTS` (the engine already built a chain over the handle).
//!
//! Rejected: `IMFSourceReader` + `MF_SOURCE_READER_D3D_MANAGER` + video processing does return
//! pixels (NV12 staging, no compositor): measured 20.3-24.3 ms CPU/frame decode alone, 25.3-31.2
//! ms with the staging copy, vs 128.99 ms/frame for the engine path (345 frames in 8.01 s / 44.50
//! s CPU; instrument `tests::video_take_cost`). Still software decode, and it would lose the
//! engine's presentation clock, WASAPI audio client and error channel; `BGRA` was refused
//! `MF_E_INVALIDMEDIATYPE` (only `NV12` negotiated). Lesson: a GPU buffer (`IMFDXGIBuffer`) does
//! not prove hardware decode — gate that claim on CPU cost only.
//!
//! A tick is not a frame: ticks are a 60 Hz vertical blank, so at <= 60 fps most ticks offer the
//! same PTS and `src/readers/video_player/session.rs::is_a_new_frame` returns `Take::Nothing`
//! without transferring; a 144 fps film is decoded at 144 and drawn at 60 (decoded frames never
//! shown are the largest single cost here; 4K is 4x 1080p per frame).
//!
//! Who scales: `playback::scales_here` compares the box to the picture
//! (`ENLARGEMENT_WORTH_RESAMPLING` = 1.02, either axis); a meaningfully larger box is resampled
//! here by `src/readers/video_player/frame_copy.rs::scale_rows` (bilinear separable, preview
//! thread), otherwise the engine scales on the GPU. Cost trade in `play`.
//!
//! Probes asked from outside:
//! - `header` (`src/readers/video_player/playback.rs`): source-reader read of frame size, pixel
//!   aspect, container duration, codec name and fps; builds no decoder chain. `dimensions` is its
//!   test-only shape half.
//! - `plays` = memoized `can_play` (per path + version): video stream present AND RGB32 output
//!   accepted with `MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING` (decoder + converter).
//! - `audio_probe` (`src/readers/video_player/frame_copy.rs`): the same question for a sound
//!   (decoded PCM); `src/readers/audio_track.rs` holds the card facts and memo.
//! - `position` / `duration`: the running session's engine clock in seconds (`None` with no
//!   session; `position` needs finite `>= 0`, `duration` finite `> 0`), for the audio card's
//!   clock and a pinned window's transport bar.

mod frame_copy;
mod playback;
mod session;

pub use frame_copy::audio_probe;
pub(crate) use frame_copy::{force_opaque, open_stream, unpack_pair};
pub(crate) use playback::clear_playable;
pub use playback::{
    a_video_only_retry_failed, apply_seek, audio_ended, copy_frame_into, displayed_shape, duration,
    failing_before_a_frame, failing_path, header, is_paused, is_playing, mark_unplayable, play,
    play_audio, playing_path, plays, position, resize, retry_video_only, seek, session_loops,
    set_paused, set_volume, stop, Crop, Picture,
};

// Test-only re-export for the frame-pipeline perf run (`tests::video_take_cost`); the app's
// geometry probe reads `playback::header` directly
// (`src/ui/preview_window/video_probe.rs::probe_video_geometry`).
#[cfg(test)]
pub use playback::dimensions;

// Test-only: `src/ui/preview_window/tests/video_engine.rs` calls `video_player::can_play`;
// production goes through `plays`.
#[cfg(test)]
pub use playback::can_play;

#[cfg(test)]
use frame_copy::{
    copy_row_opaque, interpolate_row, rows_read_per_destination_row, scale_rows, A_WHOLE_PIXEL,
};
#[cfg(test)]
use playback::{
    a_run_of_refusals_is_a_failure, a_sound_that_has_played_to_its_end, engine_is_failing,
    scales_here, Notify, FIRST_FRAME_GIVE_UP, TRANSFER_FAILURES_GIVE_UP,
};
#[cfg(test)]
use session::is_a_new_frame;

// Reached by the child `tests` module via `use super::*`; not part of the app API.
#[cfg(test)]
use crate::paths::plain_path;
#[cfg(test)]
use std::path::{Path, PathBuf};
#[cfg(test)]
use std::sync::atomic::{AtomicBool, Ordering};
#[cfg(test)]
use std::sync::Arc;
#[cfg(test)]
use std::time::{Duration, Instant};
#[cfg(test)]
use windows::Win32::Media::MediaFoundation::{
    IMFMediaEngineNotify_Impl, MF_MEDIA_ENGINE_EVENT_ENDED, MF_MEDIA_ENGINE_EVENT_ERROR,
    MF_MEDIA_ENGINE_EVENT_FIRSTFRAMEREADY,
};

#[cfg(test)]
mod tests;
