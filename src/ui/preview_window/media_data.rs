//! One media: what is on screen right now, the frames it is made of, and the geometry cache
//! the films were probed into.

use super::*;

pub(super) const VIDEO_GEOMETRY_CACHE_MAX_ENTRIES: usize = 512;
pub(super) static CURRENT_MEDIA: Lazy<Mutex<Option<MediaData>>> = Lazy::new(|| Mutex::new(None));
/// What a probed geometry is only valid for: the file and the version of it that
/// was probed, so a video replaced in place is probed again rather than cropped and
/// sized by the answer about the file it used to be — the same rule every other
/// held picture in this module follows.
#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) struct VideoGeometryKey {
    pub(super) path: PathBuf,
    pub(super) version: FileVersion,
}

/// Not `Copy`, for the same reason the geometry it holds is not: the sidecar in there is a
/// path, so every read out of the cache is a clone of the answer rather than a copy of it
/// (see `cached_video_geometry`).
///
/// The measured variant is the whole answer and the other is a word, and the gap between the two
/// is left unboxed on purpose: these facts live in a map capped at five hundred entries and are
/// read far more often than they are written, so the bytes a box would save are paid once per
/// entry while the allocation and the pointer chase it adds are paid on every read of the cache.
#[allow(clippy::large_enum_variant)]
#[derive(Clone)]
pub(super) enum ProbedGeometry {
    /// The shape the probe read, and the crop the detector settled on.
    Measured(VideoGeometry),
    /// The answer that there is nothing to measure: a file neither FFmpeg nor the media
    /// engine will open. It is an answer like any other and is held like one, so a file
    /// that cannot be measured is not probed again on every hover — and so the hover
    /// that is waiting for a probe can be told that the probe is done (see `video_box`).
    Unmeasurable,
}

pub(super) static VIDEO_GEOMETRY_CACHE: Lazy<
    Mutex<crate::cache::BoundedCache<VideoGeometryKey, ProbedGeometry>>,
> = Lazy::new(|| {
    Mutex::new(crate::cache::BoundedCache::new(
        VIDEO_GEOMETRY_CACHE_MAX_ENTRIES,
    ))
});

/// What the probe read of a film's first picture stream beyond its shape: the codec's own name
/// and the pace it plays at, for the facts a caption's verbose mode says.
///
/// Held beside the geometry rather than inside it so a geometry a test builds by hand stays a
/// geometry — the two are the same answer's halves, keyed the same way, and a file probed again
/// replaces both.
#[derive(Clone, Default, PartialEq)]
pub(super) struct VideoStreamFacts {
    pub(super) codec: Option<String>,
    pub(super) fps: Option<f64>,
}

pub(super) static VIDEO_STREAM_FACTS: Lazy<
    Mutex<crate::cache::BoundedCache<VideoGeometryKey, VideoStreamFacts>>,
> = Lazy::new(|| {
    Mutex::new(crate::cache::BoundedCache::new(
        VIDEO_GEOMETRY_CACHE_MAX_ENTRIES,
    ))
});

/// What the probe already read of a film's picture stream, from the cache and nothing else: the
/// answer a caption's facts are taken from at a pin's take-up, and `None` where the file has not
/// been probed or has no answer of its own.
pub(super) fn cached_video_stream_facts(path: &Path) -> Option<VideoStreamFacts> {
    let key = VideoGeometryKey {
        path: path.to_path_buf(),
        version: file_version(path),
    };

    let mut cache = VIDEO_STREAM_FACTS.lock().ok()?;
    cache.get(&key).cloned()
}

/// The geometry cache's own guard, a poisoned lock included.
///
/// What is behind it is a map of facts — a shape, a crop, the answer that there is neither —
/// and there is no invariant a panic could have left half applied, so a lock a panicked probe
/// poisoned is one to read anyway rather than one that reads as an empty cache for the rest
/// of the run: an empty cache is `video_probe_due` true on every hover, which is a probe
/// started, and waited on, for every file that is hovered (see `hidden_epoch` for the same
/// reading of a lock that holds a fact).
pub(super) fn video_geometry_cache(
) -> MutexGuard<'static, crate::cache::BoundedCache<VideoGeometryKey, ProbedGeometry>> {
    match VIDEO_GEOMETRY_CACHE.lock() {
        Ok(cache) => cache,
        Err(poisoned) => poisoned.into_inner(),
    }
}

/// Media data that can be either static or animated
pub(super) struct MediaData {
    /// Frames behind an `Arc` so a frame handed over by the image cache is the same
    /// allocation rather than a copy of it — a still is decoded once and then shared by
    /// every hover that shows it again (see `ImageCacheEntry`).
    ///
    /// The two places that write into a frame in place ask for it mutably, which copies
    /// only if something else is still holding it: a loading frame and a native video
    /// frame, neither of which is a frame the cache has.
    pub(super) frames: Vec<Arc<ImageFrame>>,
    /// Shared frame queue for streaming decode (animated formats append here)
    pub(super) shared_frames: Option<Arc<Mutex<StreamedFrames>>>,
    /// Signal from the background thread that all frames have been decoded
    pub(super) all_frames_loaded: Option<Arc<AtomicBool>>,
    /// How many frames the file has, when a decode has read it to its end: what lets a run that
    /// already holds every place of the file play round before the pass that answers its head has
    /// finished (see `known_frame_count`).
    pub(super) known_total_frames: Option<usize>,
    pub(super) current_frame: usize,
    pub(super) last_frame_time: Instant,
    pub(super) media_type: MediaType,
    /// Cancellation token for background decode work.
    pub(super) stream_cancel: Option<Arc<AtomicBool>>,
    // For video playback using ffplay
    pub(super) video_process: Option<PlayerProcess>,
    pub(super) loading_start: Option<Instant>,
    /// Where a text preview is scrolled to, when it scrolls at all.
    pub(super) text_state: Option<TextPreviewState>,
    /// The share the sound's card frame was painted at, when this media
    /// is a sound's card: the size the frame was first painted at,
    /// which is part of the drawing rather than of the configuration
    /// (see `load_audio_card`, the one writer).
    ///
    /// A card on screen is drawn at the share it was drawn with for as
    /// long as that drawing is on screen: every repaint of it — the
    /// clock-and-bar repaint (`refresh_audio_card`) and the relayout a
    /// maximize or a resize asks for (`relayout_audio_card`) — paints
    /// with the options that share names rather than asking the
    /// configuration again, so a change to Audio Scaling reaches the
    /// next hover and the next pin only, the bargain every other
    /// Scaling setting already makes. A pin keeps its own copy of the
    /// same share, taken up from this one (see
    /// `PinnedPreview::audio_scale`), which is why the two cannot drift
    /// apart the way the pin's dpi and its box do not.
    ///
    /// Nothing at all for a media of another kind, whose frame is not a
    /// sound's card and is never painted from the configuration.
    pub(super) audio_scale: Option<PreviewScale>,
    /// The pace this picture plays at, for one that plays: its own, and the one a hand asked for
    /// at the pin's FPS control (see `AnimationPlayback`).
    pub(super) animation: AnimationPlayback,
    /// Whether this picture is held on its own frame rather than playing, for one a hand paused at
    /// the pin's own button: the loop that walks the frames leaves one that is held where it is
    /// until the button is pressed again (see `MediaData::holds_its_frame`).
    ///
    /// It is a field of the media rather than of the pin because a decode begun at a frame lands a
    /// media of its own, exactly as the drag's own hold is an atomic rather than a flag on the
    /// media (see `PICTURE_HELD_ON_ITS_FRAME`) — and because the loop's walk is a question about
    /// the media alone.
    pub(super) paused: bool,
    /// The frame a hand on a picture's track is shown while the frame it named is not in the run yet:
    /// one frame taken from the index or the scrub, with this media's playhead and stream untouched
    /// (see `show_the_frame_of`).
    ///
    /// It is not a playhead. A hand's frame is a place being read rather than where the file plays
    /// from, so `current_frame_of_file` never reads it while `current_frame` — and every repaint,
    /// bubble and zoom drawn from the frame on screen — does.
    pub(super) shown_for_the_hand: Option<Arc<ImageFrame>>,
}

/// Paint a band of a layered window one flat opaque colour, for a window whose media is not there.
///
/// A layered window's hit testing and its compositing are both answered by the shape of its
/// pixels, which is why a video pin leaves its middle band transparent for another process's
/// window to show through. That arrangement has one failure mode and this is it: hide the player
/// and the band stops being a hole for something and becomes a hole, with the desktop visible
/// through a window the hand is dragging.
///
/// The alpha is forced opaque rather than blended, because a translucent fill over nothing is the
/// same hole at lower contrast, and because the point of the band while a drag lasts is to stop
/// being a picture at all.
pub(super) fn fill_band_opaque(out: &mut [u8], width: u32, origin_y: u32, height: u32) {
    fill_band(out, width, origin_y, height, [0, 0, 0, 255]);
}

/// Paint a band of a layered window one flat opaque colour of the chrome's: the frame a pinned
/// document is given around the viewer standing in it, which is chrome rather than a picture (see
/// `PIN_DOCUMENT_MARGIN_PIXELS` and `render_pinned_preview_at`).
///
/// Opaque rather than the least a pixel can be, because this band is seen: what a compositor puts on
/// screen for it is the colour itself, and the claim on the pixel — which is the other half of why
/// it is filled at all, a transparent margin being a press that falls through to the desktop — comes
/// with the alpha. The colour arrives in the order the palette writes it and is laid down
/// premultiplied, which at an alpha of 255 is the colour itself.
pub(super) fn fill_band_opaque_with(
    out: &mut [u8],
    width: u32,
    origin_y: u32,
    height: u32,
    rgb: [u8; 3],
) {
    fill_band(out, width, origin_y, height, [rgb[2], rgb[1], rgb[0], 255]);
}

/// Paint a band of a layered window the least a pixel can be and still be this window's.
///
/// A transparent band is a band Windows hands to whatever stands behind the window, which is the
/// whole point of one where a player of this app's draws the film and the one thing that may not
/// be true of a band whose film the pin is carried by (see `film_band_is_hit_testable`). Closing
/// the hole costs the smallest coverage there is — one part in 255, premultiplied, which is a
/// white of one part in 255 — and that is a change no eye can see: what a compositor puts on
/// screen for a pixel of this band is `backdrop * 254/255 + 1`, which is the backdrop itself a
/// step away from the darkest end of it and never further than that one step.
pub(super) fn fill_band_hit_testable(out: &mut [u8], width: u32, origin_y: u32, height: u32) {
    fill_band(out, width, origin_y, height, [1, 1, 1, 1]);
}

/// Paint that least pixel over the holes of a band, leaving every pixel that is anything at all
/// exactly as it was.
///
/// It is `fill_band_hit_testable`'s claim confined to what is *nothing*: a row of a band is not
/// always the pin's to claim whole, because a pixel a picture painted is the picture's — so what is
/// written here is only ever the pixel whose coverage is zero, and a pixel with any coverage at all
/// is a pixel Windows already hit-tests as this window's (see `claim_the_holes_under_the_strips`).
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

/// Paint a band of a layered window with the backdrop its media is composited over, for the rows and
/// the columns a picture has been carried off.
///
/// A picture the wheel has zoomed into its window can be pulled off it — a pan is free — and what is
/// left behind is not a hole to be left as a hole. A layered window's hit testing is answered by the
/// shape of its pixels, so a band of transparent ones where the picture used to be is a band that
/// has stopped being this window's: a press on it would fall through to whatever stands behind the
/// pin, and a picture pulled right off would leave the hand with nothing to take hold of. So the
/// backdrop the media would have been drawn over is filled in first, and the picture is composed on
/// top of it (see `compose_media_into_band`).
///
/// What is filled is the band *less* the box the picture lands on, which is the whole of a row the
/// picture does not reach and the two strips either side of it on a row it does. The pixels the picture
/// covers are written by the compose that follows, and filling them first is a pass over a display's
/// worth of pixels thrown away: measured on a band of 3440 by 1440, the walk over every pixel of it
/// cost 2.0 ms of the 6.94 ms a 144 Hz frame has, and the strips the picture leaves cost nothing
/// measurable.
///
/// A transparent backdrop is written as the band's own emptiness, which is what the caller has
/// already left there — the same pixels either way, and the fill is the one road that has a colour
/// to place per *column* and so cannot be folded into the flat one above. What the emptiness is
/// given instead is the pin's least claim, because it is emptiness *of a picture the pin is drawn
/// by* and not a hole to the desktop: a picture with transparency in it is a band windows hands
/// the press to whatever stands behind it while the window is being carried past the picture's own
/// rows (see `claim_the_holes`).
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

    // The picture's own box, in the band's coordinates and cut to the band: the rows and columns inside
    // it are the compose's to write, and a box may be larger than the band or miss it entirely — a
    // picture a hand has carried off is drawn from outside the window (see `BandTarget::frame`).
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

/// Fill one run of a band's row with the backdrop: the whole of it where the picture does not land on
/// the row at all, and one of the two strips beside the picture where it does.
///
/// The run's own first column is what a checkerboard's squares are placed by, since they are squares
/// of the *band*: a run that counted its own columns would start the strip beside a picture on its
/// own first square rather than on the one the band is on.
///
/// The flat colours are written from one value read before the loop, which is the half of this the walk
/// over every pixel of a band could not do: the colour was chosen per pixel, and on a display's own band
/// that choice was most of what the fill cost.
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

    // Premultiplied by an alpha of 255, which is the pixel's own colour: the backdrop of a band this
    // app fills for itself is opaque where the picture over it is not, or the press the fill exists for
    // would fall through it (see `fill_band_hit_testable`). The one backdrop that is not opaque is left
    // as the caller left the band — the emptiness above, which a layered window shows the desktop
    // through — and not written as the black the colour table would make of it.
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

/// Paint the rows a band covers with one flat pixel in the premultiplied BGRA a layered window is
/// read from, leaving every row outside the band exactly as it was.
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
    /// The frame on screen, which a document the engine draws does not have.
    ///
    /// A frame a hand is shown from the index or the scrub is the frame on screen for as long as the
    /// hand is there (see `shown_for_the_hand`), which is what makes a repaint, a bubble and a zoom
    /// follow it without asking.
    pub(super) fn current_frame(&self) -> Option<&ImageFrame> {
        match &self.shown_for_the_hand {
            Some(frame) => Some(frame.as_ref()),
            None => self.frames.get(self.current_frame).map(AsRef::as_ref),
        }
    }

    /// The place the frame on screen is at in its own file, which is the place a picture that plays
    /// carries across a decode — never the frame's index among the frames in hand, which a release
    /// and a decode begun part-way through the file both move (see `ImageFrame::file_index`).
    ///
    /// And never a frame a hand is being shown (`shown_for_the_hand`): that is a place being read,
    /// not where the file plays from.
    pub(super) fn current_frame_of_file(&self) -> Option<usize> {
        self.frames
            .get(self.current_frame)
            .map(|frame| frame.file_index)
    }

    /// The index among the frames in hand of the frame carrying the file's first frame, when the run
    /// holds one — which is what says whether a run that has played to the end of what it holds may
    /// wrap round at all.
    ///
    /// The frames are the file's and not always from its first frame — a decode begun at a place
    /// holds the file's tail until the pass that answers its head arrives — so the start of the file
    /// is found by the index each frame carries rather than by its place in the list.
    ///
    /// `None` for a run whose head was never delivered: a decode begun part-way whose head pass was
    /// cancelled, so the run holds the file's tail and nothing else. Such a run has no start to wrap
    /// to — wrapping to its own first frame is a picture that plays its tail and then replays it for
    /// good — so nothing wraps to it (see `advance_frame`).
    fn frame_of_file_start(&self) -> Option<usize> {
        self.frames.iter().position(|frame| frame.file_index == 0)
    }

    /// The frame of this media nearest `index` in the file, with where it is: what a hand is shown
    /// while the frame it named is still being decoded (see `show_the_frame_of_the_file`).
    pub(super) fn nearest_frame_to(&self, index: usize) -> Option<(usize, Arc<ImageFrame>)> {
        self.frames
            .iter()
            .map(|frame| (frame.file_index.abs_diff(index), frame.file_index, frame))
            .min_by_key(|(distance, file_index, _)| (*distance, *file_index))
            .map(|(_, file_index, frame)| (file_index, Arc::clone(frame)))
    }

    /// How much of this media's frames may be held at once.
    ///
    /// **A pinned picture is held whole up to the budget the tray's `Performance → Memory → Animated
    /// WEBP` row names**, which is what leaves the run it decoded the single source of truth a drag,
    /// a click and a release all read: a run that fits is decoded once and every frame of it stays,
    /// so a frame a hand names is a playhead put down on it rather than a decode begun again (see
    /// `show_the_frame_of` and `retained_room`'s counterpart in `pin_index`, which reads a run this
    /// one cannot hold). A hover keeps the constant, since a hover is never dragged.
    pub(super) fn retained_room(&self) -> usize {
        if self.media_type.is_animation() && super::pinned() {
            crate::config::config::animated_webp_budget_bytes()
        } else {
            ANIMATION_RETAINED_BYTES
        }
    }

    /// Put the playhead on the frame the file carries `index` at, answering whether that frame is
    /// one of those in hand.
    ///
    /// A picture whose frames have all been decoded is taken to one by moving the playhead rather
    /// than by decoding the file again from that place: a hand dragging a bar across a picture of a
    /// few thousand frames asks for a frame per column of the track, and a decode per column is a
    /// drag that lags the hand it is following (see `show_the_frame_of_the_file`). A frame of a file
    /// that is still streaming is answered "not in hand", which is the caller's cue to show the
    /// nearest frame it has instead of this one.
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
        // The clock is set to now rather than left where it stood: the frame the hand put the
        // picture on is a frame that begins here, and a delay counted from the frame before it
        // would hold it for a stretch of somebody else's.
        self.last_frame_time = Instant::now();
        true
    }

    pub(super) fn current_pixels(&self) -> &[u8] {
        self.current_frame()
            .map(|frame| frame.pixels.as_slice())
            .unwrap_or(&[])
    }

    /// Repaint a sound's card with the clock as it stands, answering whether the frame on
    /// screen changed.
    ///
    /// A painted preview is drawn once and held, so the two things about a card that move are
    /// drawn by asking for the page again — the same arrangement a text preview's scrolling has
    /// (see `repaint_text_preview`), and what keeps the card's own layout in one place: the box
    /// the box it is painted in the box it is painted in again, and only the clock, the bar under
    /// it, the scroll of a name or a facts line the card has no room for, what the card's own
    /// controls are saying and the pulse of the mark beside the name differ.
    ///
    /// `chrome` carries the whole of that last one, the loop's `playing` included — it is read in
    /// one look by `pinned_audio_chrome` rather than handed over beside itself, because both
    /// callers of this are reached with the media's own lock held and a pin's lock asked from
    /// under it is the re-entrancy `toggle_pinned_playback` is written down for.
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
        // The clock and the creeping bar keep their own cadence, but the
        // size they are painted at stays where the frame was first painted:
        // the share the frame was painted at is part of the drawing, so
        // this repaint paints with the options that share names rather
        // than asking the configuration again — a change to Audio Scaling
        // does not reach a card already on screen, only the next hover
        // and the next pin. The theme is the one exception, and the
        // Theme setting's own: it still re-styles a card on screen,
        // composed over the font the remembered share names (see
        // `current_audio_theme`). A frame that remembers none — a media of
        // another kind — is painted with the configuration's, as it always
        // was.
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

    /// Paint the card again at a box of a different size: what a pinned preview of a sound
    /// costs when its window is maximized or resized. It is the question `refresh_audio_card`
    /// answers asked of the box the card is being given rather than of the one it already has —
    /// and it is handed the loop's own clock whole (`AudioCardClock`), which is the same thing a
    /// repaint reads out of it (see `relayout_pinned_media`).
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
        // The layout a maximize or a resize asks for is asked of the frame
        // as it stands: the card is still one card at the share it was
        // painted at, whatever the configuration has moved on to, so the
        // options are the ones the frame's remembered share names here
        // too (see `refresh_audio_card` for the composition, which this
        // paints with as well — the theme still follows the
        // configuration, the font size still does not).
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

    /// Whether the frame on screen is opaque everywhere, which is what lets a repaint copy
    /// it rather than blend it (see `ImageFrame::opaque`).
    pub(super) fn current_frame_is_opaque(&self) -> bool {
        self.current_frame().is_some_and(|frame| frame.opaque)
    }

    /// Check if all frames have finished streaming
    pub(super) fn is_fully_loaded(&self) -> bool {
        match &self.all_frames_loaded {
            Some(flag) => flag.load(Ordering::Acquire),
            None => true, // No streaming = already complete
        }
    }

    /// Whether the decode behind this media has stopped: its thread has left, whatever it left the
    /// queue holding (see `StreamedFrames::finished`).
    ///
    /// **It is not the same answer as `is_fully_loaded`**, and the difference is the whole of what a
    /// cancelled or failed stream is: a thread that is gone is a player that has nothing left to
    /// wait for, while a file that is whole is a player that may wrap round to its first frame. A
    /// media with no queue behind it has no decoder to wait for either.
    pub(super) fn stream_has_finished(&self) -> bool {
        self.shared_frames.as_ref().is_some_and(|shared| {
            // Read through a poison rather than refused: the one road that leaves this lock poisoned
            // is a decoder that panicked while holding it, and that is a thread that has certainly
            // left (see `FrameStreamFinished`).
            shared
                .lock()
                .unwrap_or_else(|poisoned| poisoned.into_inner())
                .finished
        })
    }

    /// Whether the decode behind this media stopped short of the whole file — cancelled, failed, or
    /// a pass whose head was never delivered — so the run in hand is not one that can wrap round to
    /// the frame the file begins with (see `frame_of_file_start`).
    pub(super) fn run_stopped_short(&self) -> bool {
        self.shared_frames.is_some() && self.stream_has_finished() && !self.is_fully_loaded()
    }

    /// Whether the run in hand is the file's places from its first one with no gap, which is what
    /// its length has to be read against: a run that begins at the file's tail or holds a hole in
    /// the middle is not the file however many frames it has (see `known_frame_count`).
    pub(super) fn has_contiguous_frames_from_start(&self) -> bool {
        !self.frames.is_empty()
            && self
                .frames
                .iter()
                .enumerate()
                .all(|(index, frame)| frame.file_index == index)
    }

    /// How long the file is, when the app has been told: the run's own length once it is the file
    /// entire, and otherwise what a decode that read the file to its end says it has (see
    /// `StreamedFrames::total_frames`).
    ///
    /// **It is not `frames.len()` for a run that is not the whole file**: a decode begun at a place
    /// answers the file's tail first, and the run is shorter than the file until the pass that
    /// answers its head has run — which is exactly the stretch in which a picture that has played
    /// to the last frame in hand needs to know whether there are more places of the file to come.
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

    /// Whether every frame the file has is in hand, which is a run that may play round to its first
    /// frame even though the pass that answers its head has not finished sharpening it (see
    /// `advance_frame` and `StreamedFrames::total_frames`).
    pub(super) fn has_all_file_frames(&self) -> bool {
        !self.frames_were_released()
            && self.known_frame_count().is_some_and(|total| {
                self.frames.len() == total && self.has_contiguous_frames_from_start()
            })
    }

    /// Pull newly decoded frames from the shared buffer, then give back the
    /// frames that have already been played.
    ///
    /// Frames are only taken while the retained window has room: the decoder
    /// waits once its queue is full, so this is what keeps a long animation from
    /// decoding itself into memory faster than it is shown. The window stops
    /// meaning anything once the decoder is done with the file — there is nothing
    /// left to hold back, and the frames it finished with are frames of the
    /// animation whatever is in hand.
    ///
    /// A place the run already holds is that place sharpened rather than a second frame pushed
    /// beside it. A box change keeps the whole of the run the pin was playing around the frames its
    /// own decode answers with (see `merge_the_run`), and that decode goes on answering the same
    /// file's places in the same order — so each frame that arrives takes the place of the one drawn
    /// for the box before it. Pushed instead, they would hold the file's head and its tail twice,
    /// one under the other, and the playhead would be moved off every place a hand names by however
    /// many duplicates arrived behind it (see `show_the_frame_of`).
    ///
    /// **A run that has given nothing back is the file in the order it names**, so a place the run
    /// does not hold is put where its `file_index` says rather than at the end of the list: a decode
    /// a take-up resumes at the file's tail answers the head last, and a head pushed behind that tail
    /// is a run whose start is in its middle — and the loop the player then takes is the head's alone
    /// (see `advance_frame`).
    pub(super) fn sync_shared_frames(&mut self) {
        let Some(shared) = self.shared_frames.clone() else {
            return;
        };

        // **A window that is full gives frames back before it takes more.** The decoder parks once
        // its queue is full, so a run held to the roof with the playhead on its last frame has no
        // room for the frame it is waiting on: what has already been played is released first, and
        // the room this tick has is the room that release made (see `release_played_frames`).
        let retained_bytes: usize = self.frames.iter().map(|frame| frame.pixels.len()).sum();
        let retained_bytes = if retained_bytes >= self.retained_room() && !self.is_fully_loaded() {
            self.release_played_frames(self.frames.len() <= self.current_frame + 1)
        } else {
            retained_bytes
        };

        // A playhead with nothing ahead of it is a picture that has stopped, and one frame is taken
        // for it whatever the window says: a frame larger than the whole room still arrives, one at
        // a time, rather than the playhead deadlocking against a decoder that is waiting for it.
        let starved = self.frames.len() <= self.current_frame + 1;
        let takes_the_whole_queue = retained_bytes < self.retained_room()
            || self.is_fully_loaded()
            || self.stream_has_finished();
        if takes_the_whole_queue || starved {
            let result = shared.lock();
            if let Ok(mut streamed) = result {
                // **How long the file is arrives with the pass that read it to its end**, and it is
                // taken here rather than off the queue: a decode resumed at the file's tail answers
                // no frame at all in the stretch this is learned in — a file two frames long, or a
                // place two frames from its end — and a run told its length only when a frame comes
                // with it is a run that has played to its last frame with the file still unseen
                // (see `known_frame_count`).
                if self.known_total_frames.is_none() {
                    self.known_total_frames = streamed.total_frames;
                }
                if !streamed.queue.is_empty() {
                    // A streamed frame is made by the decoder thread and handed over once, so wrapping
                    // it here is the only allocation it ever needs.
                    let take = if takes_the_whole_queue {
                        streamed.queue.len()
                    } else {
                        1
                    };
                    // Whether the run in hand has given frames back, read under the lock the decoder
                    // ends a pass under so that a release cannot pass between this and the frames
                    // being placed: one answer places the whole of what arrives (see
                    // `release_played_frames`).
                    let released = streamed.released;
                    for frame in streamed.queue.drain(..take) {
                        let frame = Arc::new(frame);
                        let held = self
                            .frames
                            .iter()
                            .position(|held| held.file_index == frame.file_index);
                        match (held, released) {
                            // **A place the run already holds is that place sharpened rather than a
                            // second frame pushed beside it** (see the note above).
                            (Some(at), false) => self.frames[at] = frame,
                            (Some(at), true) if at >= self.current_frame => self.frames[at] = frame,
                            // A place re-delivered from behind the playhead of a run that gave frames
                            // back is the file coming round to it again and not a frame to sharpen
                            // where the playhead has already been: it takes its turn at the end of the
                            // ring, and the frame behind the playhead makes room for it.
                            (Some(at), true) => {
                                self.frames.remove(at);
                                self.current_frame -= 1;
                                self.frames.push(frame);
                            }
                            // **A run that has given frames back plays the file round out of the
                            // decoder's queue**, so a place it no longer holds is the next frame it
                            // shows.
                            (None, true) => self.frames.push(frame),
                            // **A run that has given nothing back is the file in its own order**, so a
                            // place it does not hold yet belongs where its own index says and not at
                            // the end of the list (see the note above).
                            (None, false) => {
                                let at = self
                                    .frames
                                    .partition_point(|held| held.file_index < frame.file_index);
                                let had_frames = !self.frames.is_empty();
                                self.frames.insert(at, frame);
                                // The frame the playhead stands on is the same frame it stood on: a
                                // place inserted behind it moves the index and not the place.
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

    /// Whether the player has given back frames it already showed.
    pub(super) fn frames_were_released(&self) -> bool {
        self.shared_frames
            .as_ref()
            .and_then(|shared| shared.lock().ok().map(|streamed| streamed.released))
            .unwrap_or(false)
    }

    /// Give back the frames behind the playhead once enough of them have piled up.
    /// Without this a long animation would either stop part-way at a fixed size
    /// cap or keep its whole decoded length in memory; with it, playback stays
    /// inside a fixed window while the decoder replays the file to loop.
    ///
    /// Two things have to hold before a frame is given back, and both of them are
    /// about a promise the player makes to itself: the frames that are dropped are
    /// frames that have to be decoded again. The window has to be full, which is
    /// the only thing a release is for — an animation that fits `retained_room` is held
    /// whole, plays from beginning to end and
    /// wraps back into the frame it started on, and the file is read once for all
    /// of it. And the decoder has to still be working, which is settled under the
    /// same lock the decoder takes as it ends a pass: a decoder that has finished
    /// with a file has nothing to decode again.
    ///
    /// **`starved` is a playhead with no frame ahead of it**, which is a picture the decoder is
    /// waiting on rather than one that is playing: every frame behind the playhead is given up
    /// without the wait for sixteen megabytes of them, and the frame the playhead stands on is kept —
    /// the queue's next frame is what lands after it. It is the window that makes room for the frame
    /// the file is one decode away from (see `await_frame_queue_room`).
    ///
    /// Answers how much is held after the release.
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
        // A decoder that is done with the file has nothing left to decode, whatever it ended with:
        // a frame dropped here is a frame that could never come back.
        if streamed.decoded || streamed.finished {
            return retained_bytes;
        }

        // The frames before the one behind the playhead are the ones nothing will be shown of
        // again — and a starved playhead gives up the frame it stands on as well, where the queue
        // has the frame it moves on to: a picture with nothing ahead of it is a picture the decoder
        // is holding the next frame for, and the room is that frame's.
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

    pub(super) fn advance_frame(&mut self) -> bool {
        // Pull in any new frames from streaming decode
        self.sync_shared_frames();

        // **A picture a hand paused stands on the frame it was paused on.** The button at the start
        // of its bar holds it here rather than anywhere a player could be told, so the walk below is
        // not asked to move it at all (see `hold_the_picture_itself`). The frames a held picture
        // takes in above are taken all the same — the decode is the file's own and stops on its own
        // queue — so letting go plays on from the frames already in hand.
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
                    // Every frame the file has is in memory, so the playhead wraps round to the start of
                    // the run — and a run that gave nothing back is the file in its own order (see
                    // `sync_shared_frames`), so its first frame is where the file's order starts: the
                    // frame the file begins with for a run that reaches zero, and the place the
                    // file's tail begins for one that does not. Either way the whole of the run plays
                    // round, rather than the head the decode ended on replaying on its own.
                    //
                    // **A run that is the file entire wraps before its decode says so.** The pass that
                    // answers the file's head is the last one run, and the frames a take-up inherited
                    // from its hover already make the run the whole of the file once the resumed pass
                    // has reached its end: waiting for `all_frames_loaded` there is the picture frozen on
                    // the file's last frame until a sharpening pass nobody is waiting for finishes (see
                    // `has_all_file_frames`).
                    //
                    // A run whose head was never delivered has no such start, and it is held where
                    // it stands rather than wrapped: wrapping to its own first frame is the file's
                    // tail replayed from the top for as long as the picture is up — the cycle a
                    // cancelled head pass used to turn into.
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
                    // Still streaming, or the start of the animation has been
                    // released to stay inside the memory window: hold this frame
                    // until the next one arrives. Keep the next streamed frame
                    // immediately eligible instead of adding another full-frame
                    // delay.
                    self.last_frame_time = Instant::now()
                        .checked_sub(delay)
                        .unwrap_or_else(Instant::now);
                    break;
                }
            } else {
                break;
            }
        }

        // The playhead is snapped forward when it is late by more than a second
        // past the delay the frame it is on asks for — a machine that slept, a
        // decode that took far longer than the frame it was for — so that catching
        // up cannot run on across several loops.
        //
        // The frame's own delay is part of what late means, and leaving it out is
        // what a frame held for a long time used to cost: a GIF frame that waits
        // two seconds is a frame waiting for two seconds and not a playhead that
        // has fallen behind, so a snap on a flat second reset the clock every tick
        // and a delay of a whole second or more could never be reached — an
        // animation whose first frame is held for 1.2 seconds sat on that frame
        // for good.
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

    /// Returns true if this media is an animation still being decoded
    pub(super) fn is_streaming(&self) -> bool {
        self.media_type.is_animation() && !self.is_fully_loaded() && !self.stream_has_finished()
    }

    pub(super) fn should_draw_streaming_overlay(&self) -> bool {
        if !self.is_streaming() || self.frames.len() > 1 {
            return false;
        }

        self.loading_start
            .map(|s| s.elapsed() <= Duration::from_millis(STREAMING_SPINNER_MAX_MS))
            .unwrap_or(false)
    }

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

    pub(super) fn cancel_background_work(&mut self) {
        if let Some(flag) = self.stream_cancel.take() {
            flag.store(true, Ordering::Release);
        }
    }

    /// Take the frame the media engine has ready into the one frame a preview of this kind
    /// is composed of, answering whether there was one to take.
    ///
    /// A video played by the media engine is not a file that is decoded once and drawn
    /// again — it is a new picture every frame — so the frame the placeholder was made of
    /// is the frame every one after it lands in. That is also what keeps a playing video
    /// from allocating: the buffer is written into rather than replaced, and the frames
    /// that arrive between repaints are simply the ones that are never seen.
    pub(super) fn take_native_video_frame(&mut self) -> bool {
        // Asked for mutably rather than reached into through the `Arc`: a native video frame
        // is written over and over, so this is the one place the frame is genuinely owned
        // alone and the borrow is not a copy.
        let Some(frame) = self.frames.first_mut().map(Arc::make_mut) else {
            return false;
        };

        let Some((width, height)) = video_player::copy_frame_into(&mut frame.pixels) else {
            return false;
        };

        frame.width = width;
        frame.height = height;
        // Every pixel the copy wrote was forced opaque, so the frame a video lands in is one
        // a repaint can copy rather than blend — which is the whole of what makes a video at
        // the size of the display affordable to draw sixty times a second (see
        // `video_player::copy_locked`). It is also now the only way this flag is ever set:
        // the copy above answers with nothing unless the engine has reported a frame of its
        // own, so a surface it has not drawn into never reaches the answer, and there is no
        // zeroed rectangle here for a painter to read as a picture.
        frame.opaque = true;

        true
    }
}

/// **A media put down is a decode nobody is going to show.** Its stream is told to stop here,
/// whichever road drops it — a hover replaced by another, a pin taken down, a load answered for a
/// window that has gone — so no abandoned media can leave a decoder thread parked in
/// `await_frame_queue_room` for a picture nothing is drawing (see `stream_cancel`).
impl Drop for MediaData {
    fn drop(&mut self) {
        self.cancel_background_work();
    }
}

/// The theme, Markdown rendering and font size the configuration currently selects, read once
/// per hover so a measure and the render that follow agree.
///
/// Whether a text preview is in full mode is not one of the configuration's answers: it is what
/// being pinned *means* for one. A hover is something to read and then to leave; a window the
/// user put on the screen with a key and a caption is somewhere to work, and full mode is what
/// makes one of those out of the other — the scrollbar the whole document is reachable through,
/// the text a selection can be made of, and the keys that put it on the clipboard.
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

/// The options an archive preview is laid out and painted with, read from the
/// configuration the way a text preview's are.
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

/// Whether the preview on screen is one whose appearance is baked into its
/// painted frame rather than recomposited from shared pixels.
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

/// Which kind of preview is on screen, if one is.
///
/// The media the renderer built already knows what it is, so this is the kind of
/// preview that is up rather than a classification of the file it came from. A
/// spinner is no kind: what it is standing in for has not been decided yet.
pub(super) fn current_media_kind() -> Option<PreviewType> {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type.kind()))
        .flatten()
}

/// How long a preview waits for a page before it stops waiting. An engine can be
/// held by a dialog inside Office, and a spinner that never ends is worse than
/// the picture the document saved — so past this the preview comes down and the
/// file is left alone.
pub(super) const OFFICE_RENDER_WAIT_SECS: u64 = 25;

/// How long the pointer has to have been on a file before an engine is asked to come up for it.
///
/// An engine's launch is a second or more, and an engine that is up is what the first hover of a
/// session on a document of its kind is otherwise paying for: the ask is made while the hover
/// waits, so that the start overlaps what it is waiting for rather than following it (see
/// `warm_engines_for`).
///
/// What the wait is for is the pointer rather than the engine. A hand crossing a folder is on a
/// new file every few dozen milliseconds, and what a hover is about is the file it comes to rest
/// on: an engine asked for on every file a sweep touches would be a machine full of
/// applications for a folder nobody looked at. A sixth of a second is long enough for a hand
/// that was going somewhere else to be somewhere else, and short enough that a hand that stopped
/// has the engine starting before it has finished looking at the file.
pub(super) const WARM_SETTLE_MS: Duration = Duration::from_millis(150);

/// An SVG document as `MediaData`: a kind, and no frame at all, because the engine draws
/// it in a window of its own.
///
/// This is what the loader answers with for a document, and the install path reads it as
/// the signal to hand the hover over: nothing of this app's goes on screen for one, so
/// there is no frame to install and no size to place it by.
///
/// A page of HTML the engine draws is the same kind of document as far as this is
/// concerned, and this is what it is answered with too: the one kind carries both, and the
/// engine's window is the preview either way (see `html_is_engine_drawn`, which is what
/// decides between this and a painted text preview).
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

/// A font as `MediaData`: a kind and nothing else, the same shape as a document — the
/// specimen is the engine's to draw, so there is no frame of this app's to install.
pub(super) fn engine_font_media() -> MediaData {
    let mut media = engine_svg_media();
    media.media_type = MediaType::EngineFont;
    media
}

/// A pinned page read by Chromium's own viewer as `MediaData`: the kind, and no frame of this app's
/// at all.
///
/// **It is a page the pin does not draw.** `Document → Pin Mode → Full Mode` hands a pinned document to the
/// browser standing in the band (see `engines::pdf_viewer`), and what is on screen there is Chromium's
/// window over this app's frame: nothing of the file is rasterised here, so what this carries is the
/// kind the pin's chrome is worked out by and a frame that stands for "the browser's page". A single
/// pixel is the whole of it on purpose — the band is filled from it nowhere, because the band is the
/// document's (see `paint::the_document_holds_the_band`), and the one road that wants a picture of a
/// document is the bubble a a collapsed pin leaves, which reads the page itself (see
/// `pin_bubble::grab_bubble_frame`).
pub(super) fn a_documents_media() -> MediaData {
    let frame = Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 0));

    static_image_media(frame, MediaType::Pdf)
}

/// The media a pinned window is given for a file the engine draws, when the hover it was
/// taken up from left none behind: the same kind, carrying the same nothing.
///
/// A document, a specimen and a page of HTML are shown in the engine's own window, so the
/// handover that puts one on screen deliberately leaves the media slot empty (see the loop's
/// own handover) — and a pin taken up over one finds that emptiness rather than a frame. What
/// is needed is the *kind* and nothing more: the pin reads it to know what shape the window is
/// framed by and what chrome it carries, and asks the engine itself whether the thing it is a
/// window onto is still there (see `pin_media_is_alive`).
///
/// `None` for a file this app draws itself, which is the whole of what this answers: such a
/// file has a frame of its own in the slot already, and installing an engine kind over it
/// would take a picture's window for a document's.
pub(super) fn pinned_engine_media(path: &Path) -> Option<MediaData> {
    match engine_kind_of(path)? {
        PreviewType::Vector | PreviewType::Text => Some(engine_svg_media()),
        PreviewType::Fonts => Some(engine_font_media()),
        _ => None,
    }
}

/// A still image as `MediaData`: one frame, nothing streaming.
///
/// The kind arrives with the frame rather than being decided here: a texture is a still
/// picture like any other, and the one thing that makes it a kind of its own is what it is
/// drawn over — which is the loader's to know, since the loader is what held the file.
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
