//! Preview media state on screen: `MediaData` (frames, streaming/playback state), cached video
//! probe geometry and stream facts, layered-window band fills, and media constructors.

use super::*;

/// Entry cap for `VIDEO_GEOMETRY_CACHE` and `VIDEO_STREAM_FACTS`.
pub(super) const VIDEO_GEOMETRY_CACHE_MAX_ENTRIES: usize = 512;
/// The one media currently previewed or pinned.
/// ORDER: never acquire a pin lock while holding this mutex (see `MediaData::refresh_audio_card`).
pub(super) static CURRENT_MEDIA: Lazy<Mutex<Option<MediaData>>> = Lazy::new(|| Mutex::new(None));
/// Validity key for a probed video geometry: path plus `FileVersion` (mtime + length), so a video
/// replaced in place re-probes instead of reusing stale crop/size facts (same version rule as
/// `src/ui/preview_window/image_cache.rs::ImageCacheKey`).
#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) struct VideoGeometryKey {
    pub(super) path: PathBuf,
    pub(super) version: FileVersion,
}

/// Cached probe answer for one video. Not `Copy` because `VideoGeometry` holds the sidecar
/// `PathBuf`; cache reads clone (see `src/ui/preview_window/video_probe.rs::cached_video_geometry`).
///
/// WHY unboxed (`#[allow(clippy::large_enum_variant)]`): the cache is capped at
/// `VIDEO_GEOMETRY_CACHE_MAX_ENTRIES` and read far more often than written, so the bytes a box
/// saves per entry cost an allocation and pointer chase on every read.
#[allow(clippy::large_enum_variant)]
#[derive(Clone)]
pub(super) enum ProbedGeometry {
    /// Probe measured the video: displayed shape/crop plus duration, subtitle and sidecar facts.
    Measured(VideoGeometry),
    /// Probe found no picture `FFmpeg` or the media engine can open (audio-only files are
    /// diverted to sound first; see `src/ui/preview_window/video_probe.rs::probe_video_geometry`).
    /// Cached like any answer so the file is not re-probed every hover: `video_probe_due` treats
    /// it as answered, and `dimensions::video_box` maps it to the route fallback or no preview.
    Unmeasurable,
}

pub(super) static VIDEO_GEOMETRY_CACHE: Lazy<
    Mutex<crate::cache::BoundedCache<VideoGeometryKey, ProbedGeometry>>,
> = Lazy::new(|| {
    Mutex::new(crate::cache::BoundedCache::new(
        VIDEO_GEOMETRY_CACHE_MAX_ENTRIES,
    ))
});

/// What the probe read of a film's first picture stream beyond its shape: codec name and fps,
/// shown by a pinned caption's verbose facts
/// (`src/ui/preview_window/pin_info.rs::PinInfo::capture_verbose`).
/// Held beside `VideoGeometry` so hand-built test geometries stay unchanged; keyed by the same
/// `VideoGeometryKey` and written before the geometry is cached for the same probe.
#[derive(Clone, Default, PartialEq)]
pub(super) struct VideoStreamFacts {
    pub(super) codec: Option<String>,
    pub(super) fps: Option<f64>,
}

/// Stream facts keyed like `VIDEO_GEOMETRY_CACHE` (`VIDEO_GEOMETRY_CACHE_MAX_ENTRIES`).
pub(super) static VIDEO_STREAM_FACTS: Lazy<
    Mutex<crate::cache::BoundedCache<VideoGeometryKey, VideoStreamFacts>>,
> = Lazy::new(|| {
    Mutex::new(crate::cache::BoundedCache::new(
        VIDEO_GEOMETRY_CACHE_MAX_ENTRIES,
    ))
});

/// Cached stream facts for `path`: lookup only, never probes. `None` when unprobed or when the
/// probe named neither codec nor fps (nothing is stored then).
pub(super) fn cached_video_stream_facts(path: &Path) -> Option<VideoStreamFacts> {
    let key = VideoGeometryKey {
        path: path.to_path_buf(),
        version: file_version(path),
    };

    let mut cache = VIDEO_STREAM_FACTS.lock().ok()?;
    cache.get(&key).cloned()
}

/// Lock `VIDEO_GEOMETRY_CACHE`, recovering a poisoned lock (`into_inner`).
///
/// WHY recover: the cache holds plain facts (shape, crop, `Unmeasurable`) with no half-applied
/// invariant a panic could break. Treating poison as empty would make `dimensions::video_probe_due`
/// true on every hover and restart probes for every video; same reading as
/// `src/ui/preview_window/tick.rs::hidden_epoch`.
pub(super) fn video_geometry_cache(
) -> MutexGuard<'static, crate::cache::BoundedCache<VideoGeometryKey, ProbedGeometry>> {
    match VIDEO_GEOMETRY_CACHE.lock() {
        Ok(cache) => cache,
        Err(poisoned) => poisoned.into_inner(),
    }
}

/// Clear `VIDEO_GEOMETRY_CACHE` and `VIDEO_STREAM_FACTS` so the next hover re-probes; called by
/// the away flush (`src/app/away_flush.rs::flush_the_caches`). The facts lock ignores poison
/// (`if let Ok`), unlike the geometry lock.
pub(crate) fn clear_video_geometry_cache() {
    video_geometry_cache().clear();
    if let Ok(mut facts) = VIDEO_STREAM_FACTS.lock() {
        facts.clear();
    }
}

/// One preview's media: frames, streaming/playback state, and per-kind attachments.
pub(super) struct MediaData {
    /// Frames behind `Arc<ImageFrame>` so a cached still is shared, not copied
    /// (`src/ui/preview_window/image_cache.rs::ImageCacheEntry`); `current_frame` indexes it.
    ///
    /// The only in-place writers (`update_loading_frame`, `take_native_video_frame`) call
    /// `Arc::make_mut`, which clones only if another holder exists; neither frame comes from the
    /// image cache.
    pub(super) frames: Vec<Arc<ImageFrame>>,
    /// Frame queue shared with the decoder thread for streaming animations (`StreamedFrames`).
    pub(super) shared_frames: Option<Arc<Mutex<StreamedFrames>>>,
    /// Set `true` (Release) by the decoder when the whole file was decoded with no release;
    /// `None` for non-streaming media. Read with Acquire by `is_fully_loaded`.
    pub(super) all_frames_loaded: Option<Arc<AtomicBool>>,
    /// File frame count once a decode pass read the file to its end (`StreamedFrames::total_frames`,
    /// copied by `sync_shared_frames`, carried over box changes by `keep_animation_place`). Lets
    /// a run already holding every place wrap before its head pass finishes (`known_frame_count`).
    pub(super) known_total_frames: Option<usize>,
    pub(super) current_frame: usize,
    pub(super) last_frame_time: Instant,
    pub(super) media_type: MediaType,
    /// Set `true` to cancel background decode (`cancel_background_work`, also called by `Drop`).
    pub(super) stream_cancel: Option<Arc<AtomicBool>>,
    /// `FFmpeg`/`ffplay` child player started for this preview (video or audio); `None` for
    /// engine/native playback.
    pub(super) video_process: Option<PlayerProcess>,
    pub(super) loading_start: Option<Instant>,
    /// Full-mode text state (scroll, selection); `None` for hover text snapshots and other kinds.
    pub(super) text_state: Option<TextPreviewState>,
    /// Audio Scaling share this sound card's frame was first painted at
    /// (`src/ui/preview_window/audio_engine.rs::load_audio_card`, the only writer of `Some`);
    /// `None` for non-audio media.
    ///
    /// Repaint (`refresh_audio_card`) and relayout (`relayout_audio_card`) paint through
    /// `audio_options_of(scale)`: font share pinned to this value, theme (`current_audio_theme`)
    /// and `audio_mark_offset_y` re-read from `CONFIG`. An Audio Scaling change reaches only the
    /// next hover/pin, while theme and mark offset reach a card already on screen.
    /// A pin copies this into `PinnedPreview::audio_scale` at take-up
    /// (`src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts`).
    pub(super) audio_scale: Option<PreviewScale>,
    /// Playback pace: detected file rate plus an optional pin FPS-control override
    /// (`AnimationPlayback`; see `src/ui/preview_window/media_types.rs::effective_frame_delay_ms`).
    pub(super) animation: AnimationPlayback,
    /// True while the pin's play/pause button holds this picture on its current frame
    /// (`src/ui/preview_window/pin_playback.rs::hold_the_picture_itself`). `advance_frame`
    /// returns early without moving the playhead, but still syncs incoming streamed frames.
    ///
    /// Stored on the media (not the pin) because a decode begun at a frame produces a new
    /// `MediaData` and `advance_frame` is a method on it. A track drag's hold is a separate
    /// process-wide atomic, `PICTURE_HELD_ON_ITS_FRAME` (`pin_playback::hold_the_picture_on_its_frame`).
    pub(super) paused: bool,
    /// Frame from `pin_index` or `pin_scrub` shown beside the media while the hand on a track
    /// names a frame the run does not hold (`pin_playback::show_the_frame_of`). Not a playhead:
    /// `current_frame()` serves it, while `current_frame_of_file()` and the stream ignore it;
    /// `show_the_frame_of` and `settle_the_picture_on` clear it.
    pub(super) shown_for_the_hand: Option<Arc<ImageFrame>>,
}

/// Fill a band of a layered window with opaque black (`[0, 0, 0, 255]`), for a pin band with
/// no picture drawn in it (`src/ui/preview_window/paint.rs::render_pinned_preview_at`, when a
/// film host stands empty or is gone).
///
/// WHY: layered-window hit testing and compositing follow pixel alpha. Hiding the player would
/// otherwise turn the formerly transparent band into a see-through hole showing the desktop
/// through a pin being dragged. Opacity must be 255: a translucent fill is still a hole.
pub(super) fn fill_band_opaque(out: &mut [u8], width: u32, origin_y: u32, height: u32) {
    fill_band(out, width, origin_y, height, [0, 0, 0, 255]);
}

/// Fill a band with an opaque chrome colour (alpha 255), used for the margin around a pinned
/// full-mode document viewer (`src/ui/preview_window/pin_geometry.rs::PIN_DOCUMENT_MARGIN_PIXELS`,
/// `src/ui/preview_window/paint.rs::render_pinned_preview_at`).
///
/// `rgb` is palette RGB order and is written premultiplied BGRA as `[b, g, r, 255]`. Opaque
/// because the band is visible (not just hit-testable); alpha 255 also keeps the margin from
/// passing presses through to the desktop.
pub(super) fn fill_band_opaque_with(
    out: &mut [u8],
    width: u32,
    origin_y: u32,
    height: u32,
    rgb: [u8; 3],
) {
    fill_band(out, width, origin_y, height, [rgb[2], rgb[1], rgb[0], 255]);
}

/// Fill a band with the minimum coverage that stays hit-testable: premultiplied BGRA
/// `[1, 1, 1, 1]` (alpha 1/255).
///
/// WHY: a transparent pixel of a layered window passes presses to whatever is behind it. A
/// film drawn by an external player occupies such a band and must still be the pin's
/// (`src/ui/preview_window/paint.rs::film_band_is_hit_testable`). Visually negligible:
/// composited over a backdrop the pixel is `backdrop * 254/255 + 1` in 0..=255 units, at most
/// one step from the backdrop.
pub(super) fn fill_band_hit_testable(out: &mut [u8], width: u32, origin_y: u32, height: u32) {
    fill_band(out, width, origin_y, height, [1, 1, 1, 1]);
}

/// Apply `fill_band_hit_testable` (`[1, 1, 1, 1]`) only to pixels with alpha 0, leaving every
/// pixel with any coverage untouched.
///
/// Used on chrome rows over a band that may hold a picture: painted pixels belong to the
/// picture, and zero-alpha pixels become hit-testable as this window's
/// (`src/ui/preview_window/paint.rs::render_pinned_preview_at`).
pub(super) fn claim_the_holes(out: &mut [u8], width: u32, origin_y: u32, height: u32) {
    let stride = width as usize * 4;
    if stride == 0 {
        return;
    }

    let rows = out.len() / stride;
    let first = (origin_y as usize).min(rows);
    let last = (origin_y as usize + height as usize).min(rows);
    for row in first..last {
        let Some(pixels) = out.get_mut(row * stride..row * stride + stride) else {
            return;
        };
        for pixel in pixels.as_chunks_mut::<4>().0 {
            if pixel[3] == 0 {
                *pixel = [1, 1, 1, 1];
            }
        }
    }
}

/// Fill the part of a band a picture does not cover with the backdrop for `background`,
/// leaving the `frame` box (`left, top, width, height`, band coordinates) for the compose that
/// follows.
///
/// WHY: a zoomed picture can be panned off its window; a transparent strip where it was would
/// stop being hit-tested (layered-window hit testing follows pixel alpha), passing presses
/// through and leaving nothing to drag. Filling the full band before composing measured 2.0 ms
/// of a 144 Hz frame's 6.94 ms budget on a 3440x1440 band; filling only the uncovered rows and
/// side strips costs nothing measurable
/// (see `src/ui/preview_window/paint.rs::compose_media_into_band`).
///
/// `Transparent` keeps the caller's see-through pixels as emptiness but gives zero-alpha ones
/// the `[1, 1, 1, 1]` claim (`claim_the_holes`), since the emptiness belongs to a picture the
/// pin draws; opaque variants paint flat colour or the band-aligned checkerboard.
pub(super) fn fill_band_backdrop(
    out: &mut [u8],
    width: u32,
    origin_y: u32,
    height: u32,
    frame: (i32, i32, i32, i32),
    background: TransparentBackground,
) {
    let stride = width as usize * 4;
    if stride == 0 {
        return;
    }

    let rows = out.len() / stride;
    let first = (origin_y as usize).min(rows);
    let last = (origin_y as usize + height as usize).min(rows);

    // Picture box in band coordinates, clamped horizontally; the box may be larger than the
    // band or miss it entirely (a panned zoom is drawn from outside the window; see
    // `BandTarget::frame` in `src/ui/preview_window/paint.rs`).
    let left = frame.0.clamp(0, width as i32) as usize * 4;
    let right = (frame.0 + frame.2).clamp(0, width as i32) as usize * 4;
    let (top, bottom) = (frame.1, frame.1 + frame.3);

    for row in first..last {
        let Some(pixels) = out.get_mut(row * stride..row * stride + stride) else {
            return;
        };
        let y = (row - first) as i32;

        if y < top || y >= bottom {
            fill_backdrop_span(pixels, 0, stride, background, y as u32);
            continue;
        }

        fill_backdrop_span(pixels, 0, left, background, y as u32);
        fill_backdrop_span(pixels, right, stride, background, y as u32);
    }
}

/// Fill one horizontal run `from..to` (byte offsets) of a band row with `background`.
///
/// Checkerboard columns are anchored to the band's own column (`from / 4`), so a strip beside
/// a picture lines up with the band's checker squares. Flat colours are hoisted out of the
/// pixel loop (per-pixel colour selection was most of the fill cost).
fn fill_backdrop_span(
    pixels: &mut [u8],
    from: usize,
    to: usize,
    background: TransparentBackground,
    row: u32,
) {
    let Some(span) = pixels.get_mut(from..to) else {
        return;
    };
    let first_column = from / 4;

    // Premultiplied BGRA at alpha 255 is the colour itself. Opaque so the band stays
    // hit-testable (`fill_band_hit_testable`). `Transparent` is not painted black: zero-alpha
    // pixels get only the `[1, 1, 1, 1]` claim, keeping the band see-through (`claim_the_holes`).
    let (b, g, r) = match background {
        TransparentBackground::Transparent => {
            for pixel in span.as_chunks_mut::<4>().0.iter_mut() {
                if pixel[3] == 0 {
                    *pixel = [1, 1, 1, 1];
                }
            }
            return;
        }
        TransparentBackground::Black => (0, 0, 0),
        TransparentBackground::White => (255, 255, 255),
        TransparentBackground::Checkerboard => {
            for (column, pixel) in span.as_chunks_mut::<4>().0.iter_mut().enumerate() {
                let (b, g, r) = checkerboard_color((first_column + column) as u32, row);
                *pixel = [b, g, r, 255];
            }
            return;
        }
    };

    let flat = [b, g, r, 255];
    for pixel in span.as_chunks_mut::<4>().0.iter_mut() {
        *pixel = flat;
    }
}

/// Fill rows `origin_y..origin_y + height` of a band with premultiplied BGRA `flat`, leaving
/// rows outside the band unchanged. `width` is in pixels (stride = `width * 4`); a trailing
/// partial row is ignored.
fn fill_band(out: &mut [u8], width: u32, origin_y: u32, height: u32, flat: [u8; 4]) {
    let stride = width as usize * 4;
    if stride == 0 {
        return;
    }

    let rows = out.len() / stride;
    let first = (origin_y as usize).min(rows);
    let last = (origin_y as usize + height as usize).min(rows);
    for row in first..last {
        let Some(pixels) = out.get_mut(row * stride..row * stride + stride) else {
            return;
        };
        for pixel in pixels.as_chunks_mut::<4>().0 {
            pixel.copy_from_slice(&flat);
        }
    }
}

impl MediaData {
    /// Frame on screen: `shown_for_the_hand` when a track/scrub preview is showing, otherwise
    /// `frames[current_frame]`; `None` for engine-drawn documents (no frames).
    ///
    /// Repaint, bubble and zoom read this, so they follow the hand's frame without extra plumbing.
    pub(super) fn current_frame(&self) -> Option<&ImageFrame> {
        match &self.shown_for_the_hand {
            Some(frame) => Some(frame.as_ref()),
            None => self.frames.get(self.current_frame).map(AsRef::as_ref),
        }
    }

    /// The playhead's place in the file (`ImageFrame::file_index`), not its index in `frames`
    /// (which a release or a part-way decode shifts). Ignores `shown_for_the_hand`: a hand's
    /// preview is a place being read, not where the file plays from.
    pub(super) fn current_frame_of_file(&self) -> Option<usize> {
        self.frames
            .get(self.current_frame)
            .map(|frame| frame.file_index)
    }

    /// Index in `frames` of the frame whose `file_index == 0`, if the run holds the file's head.
    /// `advance_frame` uses this to decide whether a run at its end may wrap to index 0.
    ///
    /// `None` when the head pass was cancelled: a tail-only run must not wrap to its own first
    /// frame, which would replay the tail forever.
    fn frame_of_file_start(&self) -> Option<usize> {
        self.frames.iter().position(|frame| frame.file_index == 0)
    }

    /// Frame nearest `index` in file order, returning `(file_index, Arc<frame>)`; ties break
    /// to the lower `file_index`. Used when a hand's named frame is not in hand
    /// (`src/ui/preview_window/pin_playback.rs::show_the_frame_of`,
    /// `src/ui/preview_window/pin_playback.rs::settle_the_picture_on`).
    pub(super) fn nearest_frame_to(&self, index: usize) -> Option<(usize, Arc<ImageFrame>)> {
        self.frames
            .iter()
            .map(|frame| (frame.file_index.abs_diff(index), frame.file_index, frame))
            .min_by_key(|(distance, file_index, _)| (*distance, *file_index))
            .map(|(_, file_index, frame)| (file_index, Arc::clone(frame)))
    }

    /// Byte budget for this media's `frames` (sum of pixel byte lengths).
    ///
    /// Pinned animations share the `Performance → Memory → Animated Image` budget
    /// (`crate::config::config::animated_webp_budget_bytes`) with the pin index: this run
    /// subtracts `pin_index::held_bytes()`, while the index starts with
    /// `budget - min(this run's bytes, budget / 2)` (`pin_index::index_room`). Hover and
    /// non-animation media use `ANIMATION_RETAINED_BYTES`. Keeping a fitting pinned run whole makes
    /// it the single source of truth for drag/click/release (`pin_playback::show_the_frame_of`);
    /// an over-budget run releases/replays, and indexed kinds (GIF/APNG/WebP) also build a
    /// background index run from the remaining budget (`src/ui/preview_window/pin_index.rs::start`).
    pub(super) fn retained_room(&self) -> usize {
        if self.media_type.is_animation() && super::pinned() {
            crate::config::config::animated_webp_budget_bytes()
                .saturating_sub(pin_index::held_bytes())
        } else {
            ANIMATION_RETAINED_BYTES
        }
    }

    /// Seek the run to the in-hand frame whose `file_index == index`, answering whether it is in
    /// hand. Non-animations and frames outside the run return `false` (the caller then shows
    /// `nearest_frame_to`; see `src/ui/preview_window/pin_playback.rs::show_the_frame_of`).
    ///
    /// No decode is triggered: an in-hand run is sought by moving the index, since a track drag
    /// asks for one frame per column.
    pub(super) fn show_the_frame(&mut self, index: usize) -> bool {
        if !self.media_type.is_animation() {
            return false;
        }
        let Some(at) = self
            .frames
            .iter()
            .position(|frame| frame.file_index == index)
        else {
            return false;
        };

        self.current_frame = at;
        // Restart the frame delay here: counting from the previous frame's clock would hold
        // the hand's frame for only the remainder of another frame's delay.
        self.last_frame_time = Instant::now();
        true
    }

    pub(super) fn current_pixels(&self) -> &[u8] {
        self.current_frame()
            .map(|frame| frame.pixels.as_slice())
            .unwrap_or(&[])
    }

    /// Repaint a sound's card at its current frame size with the given clock, bar chrome and
    /// beat pulse, answering whether a frame was painted.
    ///
    /// Layout size stays the existing frame's `(width, height)`; the page is asked for again
    /// (`audio_card`) so only the clock, bar, scrolled name/facts, chrome and beat differ (cf.
    /// `repaint_text_preview`). `chrome` is the pin controls' snapshot, read beforehand by
    /// `pinned_audio_chrome`; `None` for hover cards.
    ///
    /// ORDER: callers hold `CURRENT_MEDIA`; never take a pin lock here. Elsewhere the order is
    /// pin lock -> `CURRENT_MEDIA` (`pin_playback::toggle_pinned_playback`).
    #[allow(clippy::too_many_arguments)] // Each one is a distinct fact about the card being repainted.
    pub(super) fn refresh_audio_card(
        &mut self,
        path: &Path,
        elapsed: Option<f64>,
        duration: Option<f64>,
        dpi: u32,
        name_offset: i32,
        facts_offset: i32,
        chrome: Option<CardChrome>,
        beat: f32,
    ) -> bool {
        let Some(frame) = self.frames.first() else {
            return false;
        };
        let (width, height) = (frame.width, frame.height);

        let Some(mut card) = audio_card(path, elapsed, duration, name_offset, facts_offset, chrome)
        else {
            return false;
        };
        card.beat = beat;
        // Font share pinned to `audio_scale`; theme and mark offset re-read from CONFIG each
        // paint (`audio_options_of`). Audio Scaling changes reach only the next hover/pin;
        // `None` (non-audio) falls back to `current_audio_options`.
        let options = self
            .audio_scale
            .map(audio_options_of)
            .unwrap_or_else(current_audio_options);
        let Some((pixels, width, height)) =
            audio_preview::render(&card, width, height, dpi, options)
        else {
            return false;
        };

        self.frames[0] = Arc::new(ImageFrame::new(pixels, width, height, 0));
        true
    }

    /// Repaint a sound's card at a new box `size` (maximized/resized pin), answering whether a
    /// frame was painted. `clock` is the loop's `AudioCardClock`
    /// (`src/ui/preview_window/pin_lifecycle.rs::AudioCardClock`: offsets, dpi, chrome snapshot);
    /// `elapsed`/`duration` are passed separately. Same options rule as `refresh_audio_card`
    /// (see `src/ui/preview_window/pin_install.rs::relayout_pinned_media`).
    pub(super) fn relayout_audio_card(
        &mut self,
        path: &Path,
        clock: AudioCardClock,
        elapsed: Option<f64>,
        duration: Option<f64>,
        size: (u32, u32),
    ) -> bool {
        let Some(card) = audio_card(
            path,
            elapsed,
            duration,
            clock.name_offset,
            clock.facts_offset,
            clock.chrome,
        ) else {
            return false;
        };
        // Same pinned-font rule as `refresh_audio_card`: font share from `audio_scale`;
        // theme/mark offset re-read from CONFIG; `None` falls back to `current_audio_options`.
        let options = self
            .audio_scale
            .map(audio_options_of)
            .unwrap_or_else(current_audio_options);
        let Some((pixels, width, height)) =
            audio_preview::render(&card, size.0.max(1), size.1.max(1), clock.dpi, options)
        else {
            return false;
        };

        self.frames[0] = Arc::new(ImageFrame::new(pixels, width, height, 0));
        true
    }

    pub(super) fn current_width(&self) -> u32 {
        self.current_frame().map(|frame| frame.width).unwrap_or(0)
    }

    pub(super) fn current_height(&self) -> u32 {
        self.current_frame().map(|frame| frame.height).unwrap_or(0)
    }

    /// Whether the frame on screen is opaque everywhere (`ImageFrame::opaque`), letting repaint
    /// copy rather than alpha-blend it; `false` when there is no frame.
    pub(super) fn current_frame_is_opaque(&self) -> bool {
        self.current_frame().is_some_and(|frame| frame.opaque)
    }

    /// True when the whole file was decoded without releasing frames (`all_frames_loaded` set,
    /// Acquire), or always true when it is `None` (no streaming decoder/static media).
    pub(super) fn is_fully_loaded(&self) -> bool {
        match &self.all_frames_loaded {
            Some(flag) => flag.load(Ordering::Acquire),
            None => true, // No streaming = already complete
        }
    }

    /// Whether the decoder thread has left (`StreamedFrames::finished`), regardless of what it
    /// left in the queue; `false` when there is no `shared_frames` queue.
    ///
    /// Not the same as `is_fully_loaded`: a stream can finish without the whole file (cancelled,
    /// failed or head-cancelled: `run_stopped_short`), and a whole run may still be streaming its
    /// head pass (`has_all_file_frames`).
    pub(super) fn stream_has_finished(&self) -> bool {
        self.shared_frames.as_ref().is_some_and(|shared| {
            // Poison-tolerant: a decoder that panicked while holding the lock has still left,
            // and `FrameStreamFinished` sets `finished` on unwind
            // (`src/ui/preview_window/animated.rs`).
            shared
                .lock()
                .unwrap_or_else(|poisoned| poisoned.into_inner())
                .finished
        })
    }

    /// Whether the decode behind this media finished short of the whole file: it has a stream that
    /// has finished (`stream_has_finished`) but is not fully loaded (`!is_fully_loaded`). A pin
    /// take-up forces its own run for such media
    /// (`src/ui/preview_window/pin_install.rs::a_pinned_picture_needs_its_own_run`).
    pub(super) fn run_stopped_short(&self) -> bool {
        self.shared_frames.is_some() && self.stream_has_finished() && !self.is_fully_loaded()
    }

    /// Whether `frames[i].file_index == i` for every `i` from 0 (non-empty): the run holds the
    /// file's places from its first with no gap, so `frames.len()` is a valid file count.
    pub(super) fn has_contiguous_frames_from_start(&self) -> bool {
        !self.frames.is_empty()
            && self
                .frames
                .iter()
                .enumerate()
                .all(|(index, frame)| frame.file_index == index)
    }

    /// File frame count when known: `frames.len()` when fully loaded, not released and contiguous
    /// from 0; otherwise `known_total_frames` or the shared queue's `total_frames` (set once a pass
    /// read the file to its end).
    ///
    /// Not `frames.len()` for a partial run: a decode begun mid-file answers the tail first, so
    /// the run is shorter than the file until its head pass runs.
    pub(super) fn known_frame_count(&self) -> Option<usize> {
        if self.is_fully_loaded()
            && !self.frames_were_released()
            && self.has_contiguous_frames_from_start()
        {
            Some(self.frames.len())
        } else {
            self.known_total_frames.or_else(|| {
                self.shared_frames.as_ref().and_then(|shared| {
                    shared
                        .lock()
                        .ok()
                        .and_then(|streamed| streamed.total_frames)
                })
            })
        }
    }

    /// Whether the run holds every frame the file has: not released, known frame count equals
    /// `frames.len()`, contiguous from 0. Lets a run wrap before `all_frames_loaded` answers
    /// (`advance_frame`).
    pub(super) fn has_all_file_frames(&self) -> bool {
        !self.frames_were_released()
            && self.known_frame_count().is_some_and(|total| {
                self.frames.len() == total && self.has_contiguous_frames_from_start()
            })
    }

    /// Drain newly decoded frames from `shared_frames` into `frames`, then release played
    /// frames (`release_played_frames`). Called from `advance_frame` and at a relayout settle
    /// (`src/ui/preview_window/pin_install.rs`).
    ///
    /// Frames are taken only while `retained_room` has space: the decoder blocks in
    /// `animated::await_frame_queue_room` once its queue is full, capping decode-ahead memory.
    /// Once fully loaded, finished, or starved (`frames.len() <= current_frame + 1`), the room no
    /// longer limits a take (a starved run takes one frame regardless of room).
    ///
    /// Frames match by `file_index`: a place already held is replaced in place (a box change
    /// re-decodes the same file around the old run; `pin_install::merge_the_run`), never
    /// duplicated (duplicates shift the playhead index off the place a hand named;
    /// `pin_playback::show_the_frame_of`). If no frames were released, absent places are inserted
    /// at their sorted `file_index` (a mid-file decode answers the tail before the head; pushing
    /// the head after the tail would make the run start mid-file and wrap replay only the head,
    /// `advance_frame`). Once frames were released, absent places append and playback follows the
    /// decoder's replay queue.
    pub(super) fn sync_shared_frames(&mut self) {
        let Some(shared) = self.shared_frames.clone() else {
            return;
        };

        // ORDER: a full window releases played frames before taking more. The decoder parks
        // when its queue is full, so a run at the roof with the playhead on its last frame has
        // no room for the frame it waits on (`release_played_frames`).
        let retained_bytes: usize = self.frames.iter().map(|frame| frame.pixels.len()).sum();
        let retained_bytes = if retained_bytes >= self.retained_room() && !self.is_fully_loaded() {
            self.release_played_frames(self.frames.len() <= self.current_frame + 1)
        } else {
            retained_bytes
        };

        // A starved playhead (nothing ahead of it) takes at least one frame regardless of room:
        // otherwise a frame larger than the whole room would deadlock against the decoder
        // waiting for queue room (`animated::await_frame_queue_room`).
        let starved = self.frames.len() <= self.current_frame + 1;
        let takes_the_whole_queue = retained_bytes < self.retained_room()
            || self.is_fully_loaded()
            || self.stream_has_finished();
        if takes_the_whole_queue || starved {
            let result = shared.lock();
            if let Ok(mut streamed) = result {
                // File length comes from the pass that read the file to its end; copy it even
                // when the queue is empty (a decode resumed at the tail learns `total_frames`
                // without answering a frame; see `known_frame_count`).
                if self.known_total_frames.is_none() {
                    self.known_total_frames = streamed.total_frames;
                }
                if !streamed.queue.is_empty() {
                    // Decoder hands each frame over once; wrapping it in `Arc` here is its only
                    // allocation.
                    let take = if takes_the_whole_queue {
                        streamed.queue.len()
                    } else {
                        1
                    };
                    // Read `released` under the shared lock (same lock `release_played_frames`
                    // sets it under), so the whole drained batch is placed with one answer.
                    let released = streamed.released;
                    for frame in streamed.queue.drain(..take) {
                        let frame = Arc::new(frame);
                        let held = self
                            .frames
                            .iter()
                            .position(|held| held.file_index == frame.file_index);
                        match (held, released) {
                            // An already-held place is replaced (sharpened), not duplicated.
                            (Some(at), false) => self.frames[at] = frame,
                            (Some(at), true) if at >= self.current_frame => self.frames[at] = frame,
                            // Behind the playhead on a released run: the file is coming round
                            // again. Dropping the old frame shifts `current_frame` down one so the
                            // playhead keeps the same frame; the new one appends at the ring end.
                            (Some(at), true) => {
                                self.frames.remove(at);
                                self.current_frame -= 1;
                                self.frames.push(frame);
                            }
                            // Released run: an absent place is the next frame of the decoder's
                            // replay queue; append it.
                            (None, true) => self.frames.push(frame),
                            // Unreleased run: keep `frames` sorted by `file_index` (see the doc
                            // comment).
                            (None, false) => {
                                let at = self
                                    .frames
                                    .partition_point(|held| held.file_index < frame.file_index);
                                let had_frames = !self.frames.is_empty();
                                self.frames.insert(at, frame);
                                // Keep the playhead on the same frame: an insert at or before
                                // `current_frame` shifts the index (the `had_frames` guard keeps 0
                                // for an empty run).
                                if had_frames && at <= self.current_frame {
                                    self.current_frame += 1;
                                }
                            }
                        }
                    }
                }
            }
        }

        self.release_played_frames(false);
    }

    /// Whether the player has released already-played frames (`StreamedFrames::released`, sticky
    /// true). Lock poison returns `false` (same rule as `animated::frames_were_given_back`).
    pub(super) fn frames_were_released(&self) -> bool {
        self.shared_frames
            .as_ref()
            .and_then(|shared| shared.lock().ok().map(|streamed| streamed.released))
            .unwrap_or(false)
    }

    /// Release played frames from the front of `frames` once retained bytes exceed
    /// `retained_room`, answering bytes held afterward.
    ///
    /// INVARIANT: only frames the decoder can re-deliver are dropped. Release requires both:
    /// retained bytes >= `retained_room` and not `is_fully_loaded`, plus a decoder still working
    /// (`!streamed.decoded && !streamed.finished`, checked under the shared lock). After a
    /// whole-file decode or thread exit, a dropped frame could never come back.
    ///
    /// `starved` (no frame ahead of the playhead): skips the `ANIMATION_RELEASE_BYTES` threshold
    /// and, when the queue already holds the next frame, sets `keep_from` to `current_frame` so
    /// the frame behind the playhead is released too; the playhead's own frame is always kept.
    /// This makes room for the frame `await_frame_queue_room` is holding the decoder for.
    ///
    /// Draining sets `streamed.released = true`.
    pub(super) fn release_played_frames(&mut self, starved: bool) -> usize {
        let retained_bytes: usize = self.frames.iter().map(|frame| frame.pixels.len()).sum();
        let Some(shared) = self.shared_frames.clone() else {
            return retained_bytes;
        };

        if retained_bytes < self.retained_room() || self.is_fully_loaded() {
            return retained_bytes;
        }

        let Ok(mut streamed) = shared.lock() else {
            return retained_bytes;
        };
        // Decoder done with the file (`decoded` or thread `finished`): nothing can be decoded
        // again, so a dropped frame would never come back.
        if streamed.decoded || streamed.finished {
            return retained_bytes;
        }

        // Normal release keeps one frame behind the playhead (`current_frame - 1`); a starved
        // playhead with the next frame already queued is not playing, so it releases that
        // frame behind too and keeps only the frame it stands on — the room is for the queued
        // frame.
        let keep_from = if starved && !streamed.queue.is_empty() {
            self.current_frame
        } else {
            self.current_frame.saturating_sub(1)
        };
        if keep_from == 0 {
            return retained_bytes;
        }

        if !starved {
            let played_bytes: usize = self.frames[..keep_from]
                .iter()
                .map(|frame| frame.pixels.len())
                .sum();
            if played_bytes < ANIMATION_RELEASE_BYTES {
                return retained_bytes;
            }
        }

        self.frames.drain(..keep_from);
        self.current_frame -= keep_from;

        streamed.released = true;

        self.frames.iter().map(|frame| frame.pixels.len()).sum()
    }

    /// Advance the playhead by elapsed frame delays, pulling new streamed frames first
    /// (`sync_shared_frames`), answering whether the on-screen frame changed.
    ///
    /// Wraps to `frames[0]` only when the whole file is in hand (`is_fully_loaded` or
    /// `has_all_file_frames`), no frames were released, and `frame_of_file_start` finds the head;
    /// a tail-only run holds its last frame.
    ///
    /// INVARIANT: `advance_frame` never moves a paused media's playhead.
    pub(super) fn advance_frame(&mut self) -> bool {
        self.sync_shared_frames();

        // Paused by the pin's play/pause button
        // (`src/ui/preview_window/pin_playback.rs::hold_the_picture_itself`): leave the playhead
        // here. `sync_shared_frames` above still pulls frames, and the stream stops on its own
        // queue; resuming plays on from the frames already in hand.
        if self.paused {
            return false;
        }

        let frame_count = self.frames.len();
        if frame_count <= 1 {
            return false;
        }

        let fully_loaded = self.is_fully_loaded();
        let mut advanced = false;

        // Allow skipping multiple frames per call to keep up with real time.
        for _ in 0..frame_count {
            let delay = Duration::from_millis(effective_frame_delay_ms(
                &self.media_type,
                self.frames[self.current_frame].delay_ms,
                self.animation,
            ) as u64);
            if self.last_frame_time.elapsed() >= delay {
                let next = self.current_frame + 1;
                if next < frame_count {
                    // More decoded frames ahead — advance normally
                    self.current_frame = next;
                    self.last_frame_time += delay;
                    advanced = true;
                } else if (fully_loaded || self.has_all_file_frames())
                    && !self.frames_were_released()
                {
                    // Whole file in hand and unreleased: wrap to `frames[0]`. An unreleased run
                    // is kept in file order (`sync_shared_frames`), so index 0 starts the file.
                    // `has_all_file_frames` lets the run wrap before `all_frames_loaded` (the
                    // head pass may still be sharpening).
                    //
                    // A run inherited from a hover can already hold every place once the resumed
                    // pass reaches its end; waiting for `all_frames_loaded` there freezes the
                    // picture on the last frame until a sharpening pass finishes
                    // (`has_all_file_frames`).
                    //
                    // A run whose head was never delivered (`frame_of_file_start` is `None`) must
                    // not wrap to its own first frame: that would replay the file's tail forever.
                    // Hold the last frame instead.
                    if self.frame_of_file_start().is_none() {
                        self.last_frame_time = Instant::now()
                            .checked_sub(delay)
                            .unwrap_or_else(Instant::now);
                        break;
                    }
                    self.current_frame = 0;
                    self.last_frame_time += delay;
                    advanced = true;
                } else {
                    // Still streaming, or frames were released: hold this frame until the next
                    // arrives. Backdate `last_frame_time` by `delay` so the next streamed frame
                    // is eligible immediately instead of adding another full delay.
                    self.last_frame_time = Instant::now()
                        .checked_sub(delay)
                        .unwrap_or_else(Instant::now);
                    break;
                }
            } else {
                break;
            }
        }

        // Snap the clock forward when late by more than the frame's own delay + 1 s (sleep, slow
        // decode) so catch-up cannot span several loops. The frame's own delay is included: a flat
        // 1 s snap reset the clock every tick for frames with delay >= 1 s, so e.g. a 1.2 s frame
        // could never complete.
        let waiting_for = Duration::from_millis(effective_frame_delay_ms(
            &self.media_type,
            self.frames[self.current_frame].delay_ms,
            self.animation,
        ) as u64)
            + Duration::from_secs(1);
        if self.last_frame_time.elapsed() > waiting_for {
            self.last_frame_time = Instant::now();
        }

        advanced
    }

    /// True for an animated kind still being decoded: not fully loaded and its stream has not
    /// finished.
    pub(super) fn is_streaming(&self) -> bool {
        self.media_type.is_animation() && !self.is_fully_loaded() && !self.stream_has_finished()
    }

    /// Whether to draw the spinner overlay: streaming, at most one frame shown, and within
    /// `STREAMING_SPINNER_MAX_MS` (1500 ms) of `loading_start`.
    pub(super) fn should_draw_streaming_overlay(&self) -> bool {
        if !self.is_streaming() || self.frames.len() > 1 {
            return false;
        }

        self.loading_start
            .map(|s| s.elapsed() <= Duration::from_millis(STREAMING_SPINNER_MAX_MS))
            .unwrap_or(false)
    }

    /// Advance the loading spinner frame, answering whether it repainted.
    /// UNIT: 33 ms cadence, mirrored by `src/ui/preview_window/loading_paint.rs::SPINNER_TURN_MS`;
    /// keep in sync.
    pub(super) fn update_loading_frame(&mut self) -> bool {
        if !matches!(self.media_type, MediaType::Loading) {
            return false;
        }
        if self.last_frame_time.elapsed() >= Duration::from_millis(33) {
            if !self.frames.is_empty() {
                let width = self.frames[0].width;
                let height = self.frames[0].height;
                if let Some(start) = self.loading_start {
                    let elapsed_secs = start.elapsed().as_secs_f32();
                    let angle = elapsed_secs * 2.0 * std::f32::consts::PI * 1.2;
                    Arc::make_mut(&mut self.frames[0])
                        .set_pixels(render_loading_frame(width, height, angle));
                }
            }
            self.last_frame_time = Instant::now();
            return true;
        }
        false
    }

    /// Signal background decode to stop: takes `stream_cancel` and stores `true` (Release).
    /// Idempotent; called by `Drop` and explicit cancellation.
    pub(super) fn cancel_background_work(&mut self) {
        if let Some(flag) = self.stream_cancel.take() {
            flag.store(true, Ordering::Release);
        }
    }

    /// Copy the media engine's current frame into `frames[0]` (the placeholder buffer) and mark
    /// it opaque, answering whether a new frame was taken.
    ///
    /// The placeholder frame is reused for every engine frame: `video_player::copy_frame_into`
    /// overwrites its pixel buffer in place (resizing only when dimensions change), so playback
    /// does not allocate per tick; frames rendered between repaints are simply skipped. Returns
    /// `false` while the engine has no new frame.
    pub(super) fn take_native_video_frame(&mut self) -> bool {
        // `Arc::make_mut` clones only if another holder exists; a video frame is never cached,
        // so this is a unique mutable borrow over the placeholder buffer (no per-frame copy).
        let Some(frame) = self.frames.first_mut().map(Arc::make_mut) else {
            return false;
        };

        let Some((width, height)) = video_player::copy_frame_into(&mut frame.pixels) else {
            return false;
        };

        frame.width = width;
        frame.height = height;
        // `copy_frame_into` forces alpha 255 on every copied pixel
        // (`video_player::copy_locked` / `copy_row_opaque`), so repaint can copy rather than
        // blend the frame — what makes display-sized video at 60 fps affordable. This is the only
        // place `opaque` is forced without scanning pixels (`ImageFrame::opaque`); the `Some`
        // return above means the engine reported a frame, so a never-drawn surface never marks
        // the frame opaque.
        frame.opaque = true;

        true
    }
}

/// Dropping media tells its decoder to stop (`cancel_background_work`): covers hover replaced,
/// pin taken down, or a load answered for a gone window, so no abandoned media leaves a decoder
/// thread parked in `animated::await_frame_queue_room` for a picture nobody draws.
impl Drop for MediaData {
    fn drop(&mut self) {
        self.cancel_background_work();
    }
}

/// Theme, Markdown mode and font scale from `CONFIG`, read once so measure and render agree;
/// `full_mode = pinned()` (hover: look only; pin: scrollbar, selection, copy keys).
/// Lock poison falls back to `TextTheme::Light`, `MarkdownMode::Rendered`,
/// `DEFAULT_TEXT_FONT_SCALE_PERCENT`.
pub(super) fn current_text_options() -> TextPreviewOptions {
    let full_mode = pinned();

    CONFIG
        .lock()
        .map(|cfg| TextPreviewOptions {
            theme: cfg.theme,
            markdown_mode: cfg.markdown_mode,
            font_scale_percent: cfg.text_font_scale_percent,
            full_mode,
        })
        .unwrap_or(TextPreviewOptions {
            theme: TextTheme::Light,
            markdown_mode: MarkdownMode::Rendered,
            font_scale_percent: DEFAULT_TEXT_FONT_SCALE_PERCENT,
            full_mode,
        })
}

/// Theme and font scale for an archive listing, read from `CONFIG`; lock poison falls back to
/// `TextTheme::Light` and `DEFAULT_TEXT_FONT_SCALE_PERCENT`.
pub(super) fn current_archive_options() -> ArchivePreviewOptions {
    CONFIG
        .lock()
        .map(|cfg| ArchivePreviewOptions {
            theme: cfg.theme,
            font_scale_percent: cfg.text_font_scale_percent,
        })
        .unwrap_or(ArchivePreviewOptions {
            theme: TextTheme::Light,
            font_scale_percent: DEFAULT_TEXT_FONT_SCALE_PERCENT,
        })
}

/// Whether the media on screen is painted into its own frame (`MediaType::is_painted`) rather
/// than recomposited from shared pixels; `false` when nothing is on screen or the lock is poisoned.
pub(super) fn current_media_is_painted() -> bool {
    CURRENT_MEDIA
        .lock()
        .map(|media| {
            media
                .as_ref()
                .map(|media| media.media_type.is_painted())
                .unwrap_or(false)
        })
        .unwrap_or(false)
}

/// The preview kind on screen (`MediaType::kind`), or `None` when nothing is on screen, the
/// media has no kind (`Loading`, `Unplayable`), or the lock is poisoned.
pub(super) fn current_media_kind() -> Option<PreviewType> {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type.kind()))
        .flatten()
}

/// `UNIT: seconds` (25). Maximum wait for an engine-rendered page before the wait is failed and
/// the spinner is taken down; an Office dialog or slow engine cannot hold a spinner forever.
/// The engine render keeps running and caches its page for the next hover
/// (`src/ui/preview_window/event_loop.rs` page-wait cap).
pub(super) const OFFICE_RENDER_WAIT_SECS: u64 = 25;

/// Engine-drawn document as `MediaData`: kind `EngineSvg` and no frames, because WebView2 draws
/// it in its own window.
///
/// Returned by the loader for SVG documents and engine-drawn HTML pages
/// (`src/ui/preview_window/load_dispatch.rs::load_media_of_kind`); the install path checks
/// `MediaType::is_engine()` to hand the hover to `webview_preview::show` with no frame or size
/// to install. HTML shares this kind; `HoverFacts::html_drawn_by_the_engine` decides engine vs
/// painted text.
pub(super) fn engine_svg_media() -> MediaData {
    MediaData {
        frames: Vec::new(),
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::EngineSvg,
        stream_cancel: None,
        video_process: None,
        loading_start: None,
        text_state: None,
        audio_scale: None,
        animation: AnimationPlayback::default(),
        paused: false,
        shown_for_the_hand: None,
    }
}

/// Engine-drawn font specimen as `MediaData`: `EngineFont` kind, no frame (WebView2 draws it).
pub(super) fn engine_font_media() -> MediaData {
    let mut media = engine_svg_media();
    media.media_type = MediaType::EngineFont;
    media
}

/// Chromium-full-mode document as `MediaData`: `Pdf` kind with a 1x1 transparent placeholder
/// frame. The pin does not draw the document itself: `Document → Pin Mode → Full Mode` hands it
/// to WebView2's PDF viewer standing in the band (`src/engines/pdf_viewer.rs::viewer_pdf_for`),
/// and Chromium's window covers this app's frame.
///
/// The frame is deliberately one pixel: the band belongs to the document and is never filled
/// from it (`src/ui/preview_window/paint.rs::the_document_holds_the_band`). The only road that
/// wants a document picture is the collapsed pin's bubble, which renders page one from the file
/// (`src/ui/preview_window/pin_bubble.rs::grab_bubble_frame`).
pub(super) fn a_documents_media() -> MediaData {
    let frame = Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 0));

    static_image_media(frame, MediaType::Pdf)
}

/// Engine-drawn media (`EngineSvg`/`EngineFont`) for a pin with no hover media in
/// `CURRENT_MEDIA` (`src/ui/preview_window/event_loop.rs` take-up when the slot is empty, or
/// `src/ui/preview_window/pin_install.rs::take_up_a_cold_pin`). Returns the kind and no frame:
/// documents, specimens and HTML pages are drawn by WebView2's own window, so this supplies only
/// what pin chrome and liveness read (`src/ui/preview_window/pin_lifecycle.rs::pin_media_is_alive`).
///
/// `None` for kinds this app draws itself: they already have a frame in the slot, and installing
/// an engine kind over one would treat a picture as a document (`engine_kind_of` decides engine
/// kinds).
pub(super) fn pinned_engine_media(path: &Path) -> Option<MediaData> {
    match engine_kind_of(path)? {
        PreviewType::Vector | PreviewType::Text => Some(engine_svg_media()),
        PreviewType::Fonts => Some(engine_font_media()),
        _ => None,
    }
}

/// Still image as `MediaData`: one frame, no streaming state. `kind` is chosen by the loader
/// (e.g. `StaticImage`, `Design`, `Magick`, `Vector`, `Pdf`, `Comic`, `Calibre`) because the
/// loader knows what the frame is drawn over/from.
pub(super) fn static_image_media(frame: Arc<ImageFrame>, kind: MediaType) -> MediaData {
    MediaData {
        frames: vec![frame],
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: kind,
        stream_cancel: None,
        video_process: None,
        loading_start: None,
        text_state: None,
        audio_scale: None,
        animation: AnimationPlayback::default(),
        paused: false,
        shown_for_the_hand: None,
    }
}
