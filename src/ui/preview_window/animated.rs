//! The animated decoders: GIF, APNG, WebP, HEIF and JXL played as a stream of frames,
//! each with its own pacing and its own budget for what may stay decoded.

use super::*;

/// Waits while the player is far enough behind that decoding should pause.
/// Returns false when the preview was cancelled while waiting.
pub(super) fn await_frame_queue_room(
    shared: &Arc<Mutex<StreamedFrames>>,
    cancel: &Arc<AtomicBool>,
) -> bool {
    while !cancel.load(Ordering::Acquire) {
        let queued = shared
            .lock()
            .map(|streamed| streamed.queue.len())
            .unwrap_or(0);
        if queued < ANIMATION_QUEUE_FRAMES {
            return true;
        }
        std::thread::sleep(Duration::from_millis(5));
    }

    false
}

/// Marks a streaming decode's queue finished however its thread leaves — the ordinary end of the
/// file, a cancel, or a panic inside a decoder — so a picture that is waiting for frames stops
/// waiting for a thread that is gone (see `StreamedFrames::finished`).
///
/// A guard rather than a line at the end of the thread on purpose: every road out of a decoder
/// thread has to say the thread is over, and the one road that could not — a panic unwinding
/// through it — is exactly the one that would otherwise leave the spinner turning for ever.
struct FrameStreamFinished {
    shared: Arc<Mutex<StreamedFrames>>,
}

impl Drop for FrameStreamFinished {
    fn drop(&mut self) {
        // Read through a poisoned lock rather than refused: a panic inside a decoder is the case
        // this exists for, and it is the case that poisons the lock it panicked under.
        let mut streamed = self
            .shared
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        streamed.finished = true;
    }
}

/// Whether the player has given frames back, which is a run that plays the file round out of the
/// decoder's queue rather than holding it whole (see `StreamedFrames::released`).
///
/// A lock that cannot be taken answers no: a decoder that has panicked on a queue is a thread that
/// has already left, and a pass is not to be extended for one.
fn frames_were_given_back(shared: &Arc<Mutex<StreamedFrames>>) -> bool {
    shared
        .lock()
        .map(|streamed| streamed.released)
        .unwrap_or(false)
}

/// Puts one decoded frame in the stream's queue, and wakes the player where the queue was empty
/// before it: a frame pushed into a queue nothing was waiting on is a player that would otherwise
/// sleep out the whole of its own wait — a display's timer tick — before drawing it, which is a
/// picture that stutters for no reason the file gives (see `crate::app::seam::wake_preview_loop`).
fn push_streamed_frame(shared: &Arc<Mutex<StreamedFrames>>, img: ImageFrame) {
    let was_empty = match shared.lock() {
        Ok(mut streamed) => {
            let was_empty = streamed.queue.is_empty();
            streamed.queue.push_back(img);
            was_empty
        }
        // A lock that cannot be taken is a frame with no queue to go to.
        Err(_) => return,
    };

    if was_empty {
        crate::app::seam::wake_preview_loop();
    }
}

pub(super) fn load_animated_gif(
    path: &PathBuf,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    cancel: Arc<AtomicBool>,
    resume_at: usize,
) -> Option<MediaData> {
    if cancel.load(Ordering::Acquire) {
        return None;
    }

    let file = File::open(path).ok()?;
    let mut decoder = DecodeOptions::new();
    decoder.set_color_output(gif::ColorOutput::RGBA);
    let mut decoder = decoder.read_info(BufReader::new(file)).ok()?;

    let (gif_width, gif_height) = (decoder.width() as u32, decoder.height() as u32);
    let (target_width, target_height) =
        scale_dimensions(gif_width, gif_height, max_width, max_height, preview_scale);

    // The canvas every frame is composited into is the size of the GIF itself, so
    // it is the one allocation here that a file chooses, and it is asked for under
    // the same budget as a decoded picture's (see `GifCanvas::new`).
    let mut canvas = GifCanvas::new(gif_width, gif_height)?;
    let mut initial_frames = Vec::new();
    let mut initial_bytes: usize = 0;
    let mut reached_end = false;
    let mut file_index = 0usize;

    while initial_frames.len() < ANIMATION_STARTUP_FRAMES {
        if cancel.load(Ordering::Acquire) {
            return None;
        }

        let frame = match decoder.read_next_frame() {
            Ok(Some(frame)) => frame,
            Ok(None) => {
                reached_end = true;
                break;
            }
            Err(_) => return None,
        };

        canvas.composite(frame);
        let delay_ms = (frame.delay as u32 * 10).max(MIN_ANIMATION_FRAME_DELAY_MS);
        // The frames before the resume are composited and disposed all the same — a GIF frame is a
        // patch of the one before it, and what the canvas is to do with that patch afterwards is
        // the frame's own — and are not scaled into a box they are never drawn in.
        if file_index >= resume_at {
            let mut img = decode_gif_frame_to_image(
                canvas.pixels(),
                gif_width,
                gif_height,
                target_width,
                target_height,
                delay_ms,
            )?;
            img.file_index = file_index;
            initial_bytes = initial_bytes.saturating_add(img.pixels.len());
            if initial_bytes > ANIMATION_RETAINED_BYTES {
                return None;
            }
            initial_frames.push(Arc::new(img));
        }
        canvas.dispose(frame);
        file_index += 1;
    }

    if initial_frames.is_empty() {
        // A place the file does not reach — one replaced under a pin, one that shrank — is a decode
        // with nothing after it, so the whole file is read from its first frame instead: the install
        // still lands on the place (see `keep_animation_place`).
        if resume_at == 0 {
            return None;
        }
        return load_animated_gif(path, max_width, max_height, preview_scale, cancel, 0);
    }

    // A file that ends within a frame of the place the decode began at is nothing to play, so the
    // whole file is read from its first frame instead — and the install still lands on the place,
    // the ids saying where it is among the frames (see `keep_animation_place`).
    if reached_end && initial_frames.len() <= 1 {
        if resume_at == 0 {
            return None;
        }
        return load_animated_gif(path, max_width, max_height, preview_scale, cancel, 0);
    }

    if reached_end {
        // A run read to its end is the whole of its file at this size; where the pin already held
        // another run of the same file, this one takes its places rather than standing beside it (see
        // `keep_animation_place`).
        return Some(MediaData {
            frames: initial_frames,
            shared_frames: None,
            all_frames_loaded: None,
            known_total_frames: None,
            current_frame: 0,
            last_frame_time: Instant::now(),
            media_type: MediaType::AnimatedGif,
            stream_cancel: Some(cancel),
            video_process: None,
            loading_start: None,
            text_state: None,
            audio_scale: None,
            animation: AnimationPlayback::detected(path),
            paused: false,
            shown_for_the_hand: None,
        });
    }

    let shared = Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    }));
    let shared_clone = Arc::clone(&shared);
    let loaded_flag = Arc::new(AtomicBool::new(false));
    let loaded_flag_clone = Arc::clone(&loaded_flag);
    // The startup fill stopped after every frame it read from `resume_at` onward, and the decoder it
    // stopped in comes with it: the pass that follows carries on from that decoder rather than
    // opening the file and decoding every frame before it again (see the pass below).
    let startup_frames = initial_frames.len();
    let skip_frames = resume_at.saturating_add(startup_frames);
    let mut startup_stream = Some((decoder, canvas));
    let path_clone = path.clone();
    let cancel_clone = Arc::clone(&cancel);
    std::thread::spawn(move || {
        // The queue is marked finished however this thread leaves, a panic inside the decoder
        // included (see `FrameStreamFinished`).
        let _finished = FrameStreamFinished {
            shared: Arc::clone(&shared_clone),
        };
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(move || {
            // Whether the pass about to run is the one the startup fill handed over: it begins where
            // that fill stopped, at the file's own decoder, and every pass after it begins the file
            // at its first frame.
            let mut is_first_pass = true;
            // Whether the file's head — the frames before the place a box change asked the decode to
            // begin at — is in hand. A resumed pass owes it, and the pass that answers it ends where
            // that place begins: the frames after the place are the ones the decode already answered
            // with, and decoding them again would hold the file's tail twice (see the pass rule below).
            let mut head_done = resume_at == 0;
            // Whether a pass has decoded the whole of the file with nothing given back, which is the
            // only thing that makes the run in the player's hands the file entire (see the pass rule
            // below).
            let mut decoded_whole = false;

            loop {
                // Where this pass begins in the file: the startup fill's own place on the pass it
                // handed over, and the file's first frame after it.
                let start = if is_first_pass { skip_frames } else { 0 };
                let head_pass = start == 0 && !head_done;
                let mut stop_at = head_pass.then_some(resume_at);
                // **A run that has given frames back is played round out of the decoder's queue**, so
                // a head pass is not one to stop where the resumed one began: the pass that follows
                // begins at the file's first frame, and the head would be delivered a second time
                // before the tail was reached at all (see `head_done`).
                if stop_at.is_some() && frames_were_given_back(&shared_clone) {
                    stop_at = None;
                    head_done = true;
                }
                let (mut dec, mut canvas) = if is_first_pass {
                    match startup_stream.take() {
                        Some(stream) => stream,
                        None => break,
                    }
                } else {
                    let file = match File::open(&path_clone) {
                        Ok(f) => f,
                        Err(_) => break,
                    };
                    let mut dec = DecodeOptions::new();
                    dec.set_color_output(gif::ColorOutput::RGBA);
                    let dec = match dec.read_info(BufReader::new(file)) {
                        Ok(d) => d,
                        Err(_) => break,
                    };

                    // The canvas every frame is composited into is the size of the GIF itself, and the
                    // initial decode has already bounded that size (see `GifCanvas::new`).
                    let Some(canvas) = GifCanvas::new(gif_width, gif_height) else {
                        break;
                    };
                    (dec, canvas)
                };
                // The index a frame has from the file's first frame is the place this pass begins at
                // and the count of frames it has read since: the startup fill read the frames before
                // that place, so the pass it handed over begins counting there.
                let mut frame_idx = start;
                let mut cancelled = false;
                let mut failed = false;

                loop {
                    let frame = match dec.read_next_frame() {
                        Ok(Some(frame)) => frame,
                        Ok(None) => break,
                        // A file that goes bad part-way is a pass with nothing after it: the frames it
                        // did answer are the queue's, and no second pass is run for it (see `failed`).
                        Err(_) => {
                            failed = true;
                            break;
                        }
                    };

                    if cancel_clone.load(Ordering::Acquire)
                        || !await_frame_queue_room(&shared_clone, &cancel_clone)
                    {
                        cancelled = true;
                        break;
                    }

                    canvas.composite(frame);
                    let delay_ms = (frame.delay as u32 * 10).max(MIN_ANIMATION_FRAME_DELAY_MS);
                    if let Some(mut img) = decode_gif_frame_to_image(
                        canvas.pixels(),
                        gif_width,
                        gif_height,
                        target_width,
                        target_height,
                        delay_ms,
                    ) {
                        img.file_index = frame_idx;
                        push_streamed_frame(&shared_clone, img);
                    }
                    canvas.dispose(frame);
                    frame_idx += 1;
                    // The head pass ends where the resumed one began, the frames between being the ones
                    // it already answered with (see `head_done`) — unless the run has given frames back,
                    // where the pass that follows begins at the file's first frame and would deliver
                    // the head again before it reached the tail: it carries straight on instead, so the
                    // file plays round once and in order.
                    if stop_at.is_some_and(|stop| frame_idx >= stop) {
                        if frames_were_given_back(&shared_clone) {
                            stop_at = None;
                            head_done = true;
                        } else {
                            break;
                        }
                    }
                }

                if head_pass {
                    head_done = true;
                }

                // Whether the file has to be decoded again is settled under the same
                // lock the player takes before it gives frames back, so that a release
                // and the end of a pass cannot pass each other: whichever happens
                // first, the other sees it. A pass that ends after frames were given
                // back is one to run again. So is a pass that began part-way through
                // the file and ran to its end: it began where a box change asked
                // the decode to begin, which leaves the file's head undecoded, so it is
                // always followed by the pass that begins at the first frame — and the
                // two passes together leave the whole of the file in the player's hands,
                // the tail the decode began at and the head it left undecoded. A pass
                // that began at the first frame and gave nothing back is the one that
                // leaves every frame in the player's hands: the file is its own memory
                // from there, and no frame of it is ever decoded again.
                // A pass that began at the place `resume_at` asked the decode to begin is the one
                // the startup fill handed over; the frames the startup answer already holds are that
                // fill's own, and carrying on after them is not beginning part-way through the file.
                let began_part_way = is_first_pass && resume_at > 0;
                // **A pass that was cancelled or failed is not one to run again.** A released run
                // asks for the file to be decoded again and again, and a file whose frames stop
                // decoding would spin on the spot — a whole file re-read per pass, for frames that
                // never arrive — and a pass that stopped short of the file is not one that leaves the
                // run in hand the file entire either (see `decoded_whole`).
                let replay = if cancelled || failed {
                    false
                } else {
                    match shared_clone.lock() {
                        Ok(mut streamed) => {
                            // **A pass that read the file to its end says how long the file is**,
                            // whatever it does with the frames it answered: a run a take-up inherited
                            // from its hover holds every place of the file the moment this pass ends,
                            // and only the count says so before the pass that sharpens the file's head
                            // has run (see `MediaData::has_all_file_frames`). A pass that stopped at a
                            // place was not reading to the end, and one that was cancelled or failed
                            // has read a fragment of no meaning to the file's length.
                            if stop_at.is_none() {
                                streamed.total_frames = Some(frame_idx);
                            }
                            if streamed.released || began_part_way {
                                true
                            } else {
                                streamed.decoded = true;
                                decoded_whole = true;
                                false
                            }
                        }
                        // A lock that cannot be taken is nothing left to decode for.
                        Err(_) => false,
                    }
                };

                // A pass that read the file to its end says how long it is, which is a count a
                // player may be waiting on with nothing left in its queue (see `push_streamed_frame`).
                if !cancelled && !failed && stop_at.is_none() {
                    crate::app::seam::wake_preview_loop();
                }

                if !replay {
                    break;
                }
                // Whatever the pass that ended was, the one that follows begins the file
                // at its first frame.
                is_first_pass = false;
            }

            // **A run is the file entire only when a pass decoded it whole and nothing was given
            // back.** A cancelled pass, a failed one and one that ended after a release all leave the
            // player short of the file, and reading any of them as "all frames loaded" is the lie
            // that made a run of the file's tail wrap round to its own first frame for ever.
            if decoded_whole {
                loaded_flag_clone.store(true, Ordering::Release);
                // The run in the player's hands is the file entire from here, and a player waiting
                // for the rest of it is a wait to end (see `push_streamed_frame`).
                crate::app::seam::wake_preview_loop();
            }
        }));
    });

    Some(MediaData {
        frames: initial_frames,
        shared_frames: Some(shared),
        all_frames_loaded: Some(loaded_flag),
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::AnimatedGif,
        stream_cancel: Some(cancel),
        video_process: None,
        loading_start: Some(Instant::now()),
        text_state: None,
        audio_scale: None,
        animation: AnimationPlayback::detected(path),
        paused: false,
        shown_for_the_hand: None,
    })
}

/// An APNG frame iterator a streaming pass may carry into a thread of its own.
///
/// `image::Frames` boxes its iterator as a `dyn Iterator` and so says nothing about `Send`, while
/// the only iterator built here is an `ApngDecoder` over a file: the box hides that, and this says
/// it (see `apng_frames`).
struct ThreadFrames(image::Frames<'static>);

// SAFETY: `apng_frames` builds the iterator from an `ApngDecoder<BufReader<File>>` and nothing
// else, and every one of that decoder's fields is a file, the frame buffers it decodes into, and
// plain numbers — no handle to a thread, a `Rc`, or a machine resource held open.
unsafe impl Send for ThreadFrames {}

/// Open an animated PNG frame iterator for the given path.
///
/// Every frame arrives already composited onto the canvas its own frame records describe — an
/// APNG's dispose and blend operations are the decoder's (see `decode_apng_frame_to_image`) — so a
/// reader of it has no canvas of its own to keep.
pub(super) fn apng_frames(path: &Path) -> Option<image::Frames<'static>> {
    let file = File::open(path).ok()?;
    // Limits are taken at construction rather than set afterwards: a PNG reader
    // holds the ones it was built with, and every frame of the animation is read
    // through it.
    let decoder =
        image::codecs::png::PngDecoder::with_limits(BufReader::new(file), image_decode_limits())
            .ok()?;
    Some(decoder.apng().ok()?.into_frames())
}

/// APNG delays are exact ratios; clamp to the shared floor so a zero-delay
/// animation cannot spin the render loop.
pub(super) fn apng_frame_delay_ms(frame: &image::Frame) -> u32 {
    let (numerator, denominator) = frame.delay().numer_denom_ms();
    if denominator == 0 {
        return MIN_ANIMATION_FRAME_DELAY_MS;
    }
    (numerator / denominator).max(MIN_ANIMATION_FRAME_DELAY_MS)
}

/// Convert an APNG frame into an ImageFrame. The decoder already composites
/// blend and dispose operations, so every frame arrives as the full canvas.
pub(super) fn decode_apng_frame_to_image(
    source: &image::RgbaImage,
    target_width: u32,
    target_height: u32,
    delay_ms: u32,
) -> ImageFrame {
    let (source_width, source_height) = source.dimensions();
    let mut rgba = if target_width != source_width || target_height != source_height {
        image::imageops::resize(
            source,
            target_width,
            target_height,
            frame_resize_filter(source_width, source_height, target_width, target_height),
        )
        .into_raw()
    } else {
        source.as_raw().clone()
    };

    rgba_to_bgra_in_place(&mut rgba);
    ImageFrame::new(rgba, target_width, target_height, delay_ms)
}

pub(super) fn load_animated_apng(
    path: &PathBuf,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    cancel: Arc<AtomicBool>,
    resume_at: usize,
) -> Option<MediaData> {
    if cancel.load(Ordering::Acquire) {
        return None;
    }

    let mut frames_iter = apng_frames(path)?;

    let mut initial_frames = Vec::new();
    let mut initial_bytes: usize = 0;
    let mut reached_end = false;
    let mut target_size: Option<(u32, u32)> = None;
    let mut file_index = 0usize;

    while initial_frames.len() < ANIMATION_STARTUP_FRAMES {
        if cancel.load(Ordering::Acquire) {
            return None;
        }

        let frame = match frames_iter.next() {
            Some(Ok(frame)) => frame,
            Some(Err(_)) => return None,
            None => {
                reached_end = true;
                break;
            }
        };

        // The frames before the resume are read through all the same — the decoder composites each
        // one onto the last — and are not scaled into a box they are never drawn in.
        if file_index < resume_at {
            file_index += 1;
            continue;
        }

        let (target_width, target_height) = match target_size {
            Some(size) => size,
            None => {
                let size = scale_dimensions(
                    frame.buffer().width(),
                    frame.buffer().height(),
                    max_width,
                    max_height,
                    preview_scale,
                );
                target_size = Some(size);
                size
            }
        };

        let delay_ms = apng_frame_delay_ms(&frame);
        let mut img =
            decode_apng_frame_to_image(frame.buffer(), target_width, target_height, delay_ms);
        img.file_index = file_index;
        file_index += 1;
        initial_bytes = initial_bytes.saturating_add(img.pixels.len());
        if initial_bytes > ANIMATION_RETAINED_BYTES {
            return None;
        }
        initial_frames.push(Arc::new(img));
    }

    if initial_frames.is_empty() {
        // A place the file does not reach — one replaced under a pin, one that shrank — is a decode
        // with nothing after it, so the whole file is read from its first frame instead: the install
        // still lands on the place (see `keep_animation_place`).
        if resume_at == 0 {
            return None;
        }
        return load_animated_apng(path, max_width, max_height, preview_scale, cancel, 0);
    }

    // A file that ends within a frame of the place the decode began at is nothing to play, so the
    // whole file is read from its first frame instead — and the install still lands on the place,
    // the ids saying where it is among the frames (see `keep_animation_place`).
    if reached_end && initial_frames.len() <= 1 {
        if resume_at == 0 {
            return None;
        }
        return load_animated_apng(path, max_width, max_height, preview_scale, cancel, 0);
    }

    if reached_end {
        // A run read to its end is the whole of its file at this size; where the pin already held
        // another run of the same file, this one takes its places rather than standing beside it (see
        // `keep_animation_place`).
        let mut frames = initial_frames;
        frames.sort_by_key(|frame| frame.file_index);
        return Some(MediaData {
            frames,
            shared_frames: None,
            all_frames_loaded: None,
            known_total_frames: None,
            current_frame: 0,
            last_frame_time: Instant::now(),
            media_type: MediaType::AnimatedApng,
            stream_cancel: Some(cancel),
            video_process: None,
            loading_start: None,
            text_state: None,
            audio_scale: None,
            animation: AnimationPlayback::detected(path),
            paused: false,
            shown_for_the_hand: None,
        });
    }

    let shared = Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    }));
    let shared_clone = Arc::clone(&shared);
    let loaded_flag = Arc::new(AtomicBool::new(false));
    let loaded_flag_clone = Arc::clone(&loaded_flag);
    // The startup fill stopped after every frame it read from `resume_at` onward, and the iterator it
    // stopped in comes with it: the pass that follows carries on from that iterator rather than
    // opening the file and decoding every frame before it again (see the pass below).
    let startup_frames = initial_frames.len();
    let skip_frames = resume_at.saturating_add(startup_frames);
    let (target_width, target_height) = target_size?;
    let mut startup_stream = Some(ThreadFrames(frames_iter));

    let path_clone = path.clone();
    let cancel_clone = Arc::clone(&cancel);
    std::thread::spawn(move || {
        // The queue is marked finished however this thread leaves, a panic inside the decoder
        // included (see `FrameStreamFinished`).
        let _finished = FrameStreamFinished {
            shared: Arc::clone(&shared_clone),
        };
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(move || {
            // Whether the pass about to run is the one the startup fill handed over: it begins where
            // that fill stopped, at the file's own iterator, and every pass after it begins the file
            // at its first frame.
            let mut is_first_pass = true;
            // Whether the file's head — the frames before the place a box change asked the decode to
            // begin at — is in hand. A resumed pass owes it, and the pass that answers it ends where
            // that place begins: the frames after the place are the ones the decode already answered
            // with, and decoding them again would hold the file's tail twice (see the pass rule below).
            let mut head_done = resume_at == 0;
            // Whether a pass has decoded the whole of the file with nothing given back, which is the
            // only thing that makes the run in the player's hands the file entire (see the pass rule
            // below).
            let mut decoded_whole = false;

            loop {
                // Where this pass begins in the file: the startup fill's own place on the pass it
                // handed over, and the file's first frame after it.
                let start = if is_first_pass { skip_frames } else { 0 };
                let head_pass = start == 0 && !head_done;
                let mut stop_at = head_pass.then_some(resume_at);
                // **A run that has given frames back is played round out of the decoder's queue**, so
                // a head pass is not one to stop where the resumed one began: the pass that follows
                // begins at the file's first frame, and the head would be delivered a second time
                // before the tail was reached at all (see `head_done`).
                if stop_at.is_some() && frames_were_given_back(&shared_clone) {
                    stop_at = None;
                    head_done = true;
                }
                let frames = if is_first_pass {
                    match startup_stream.take() {
                        Some(frames) => frames.0,
                        None => break,
                    }
                } else {
                    match apng_frames(&path_clone) {
                        Some(frames) => frames,
                        None => break,
                    }
                };

                let mut cancelled = false;
                let mut failed = false;
                // How many frames of the file the pass has read, which is the file's length once it
                // has read them all: the frames the startup fill read are the count it starts from —
                // a pass begun past the last frame is a file that long and no longer (see
                // `StreamedFrames::total_frames`).
                let mut passed_frames = start;
                // The index a frame has from the file's first frame is the place this pass begins at
                // and the count of frames read since.
                for (index, frame) in frames.enumerate() {
                    let frame = match frame {
                        Ok(frame) => frame,
                        // A frame the decoder cannot read is a pass with nothing after it: the frames
                        // it did answer are the queue's, and no second pass is run for it (see
                        // `failed`).
                        Err(_) => {
                            failed = true;
                            break;
                        }
                    };

                    if cancel_clone.load(Ordering::Acquire)
                        || !await_frame_queue_room(&shared_clone, &cancel_clone)
                    {
                        cancelled = true;
                        break;
                    }

                    let file_index = start.saturating_add(index);
                    let delay_ms = apng_frame_delay_ms(&frame);
                    let mut img = decode_apng_frame_to_image(
                        frame.buffer(),
                        target_width,
                        target_height,
                        delay_ms,
                    );
                    img.file_index = file_index;
                    push_streamed_frame(&shared_clone, img);
                    // The head pass ends where the resumed one began, the frames between being the ones
                    // it already answered with (see `head_done`) — unless the run has given frames back,
                    // where the pass that follows begins at the file's first frame and would deliver
                    // the head again before it reached the tail: it carries straight on instead, so the
                    // file plays round once and in order.
                    let passed = file_index.saturating_add(1);
                    passed_frames = passed;
                    if stop_at.is_some_and(|stop| passed >= stop) {
                        if frames_were_given_back(&shared_clone) {
                            stop_at = None;
                            head_done = true;
                        } else {
                            break;
                        }
                    }
                }

                if head_pass {
                    head_done = true;
                }

                // Whether the file has to be decoded again is settled under the same
                // lock the player takes before it gives frames back, so that a release
                // and the end of a pass cannot pass each other: whichever happens
                // first, the other sees it. A pass that ends after frames were given
                // back is one to run again. So is a pass that began part-way through
                // the file and ran to its end: it began where a box change asked
                // the decode to begin, which leaves the file's head undecoded, so it is
                // always followed by the pass that begins at the first frame — and the
                // two passes together leave the whole of the file in the player's hands,
                // the tail the decode began at and the head it left undecoded. A pass
                // that began at the first frame and gave nothing back is the one that
                // leaves every frame in the player's hands: the file is its own memory
                // from there, and no frame of it is ever decoded again.
                // A pass that began at the place `resume_at` asked the decode to begin is the one
                // the startup fill handed over; the frames the startup answer already holds are that
                // fill's own, and carrying on after them is not beginning part-way through the file.
                let began_part_way = is_first_pass && resume_at > 0;
                // **A pass that was cancelled or failed is not one to run again.** A released run
                // asks for the file to be decoded again and again, and a file whose frames stop
                // decoding would spin on the spot — a whole file re-read per pass, for frames that
                // never arrive — and a pass that stopped short of the file is not one that leaves the
                // run in hand the file entire either (see `decoded_whole`).
                let replay = if cancelled || failed {
                    false
                } else {
                    match shared_clone.lock() {
                        Ok(mut streamed) => {
                            // **A pass that read the file to its end says how long the file is**,
                            // whatever it does with the frames it answered: a run a take-up inherited
                            // from its hover holds every place of the file the moment this pass ends,
                            // and only the count says so before the pass that sharpens the file's head
                            // has run (see `MediaData::has_all_file_frames`). A pass that stopped at a
                            // place was not reading to the end, and one that was cancelled or failed
                            // has read a fragment of no meaning to the file's length.
                            if stop_at.is_none() {
                                streamed.total_frames = Some(passed_frames);
                            }
                            if streamed.released || began_part_way {
                                true
                            } else {
                                streamed.decoded = true;
                                decoded_whole = true;
                                false
                            }
                        }
                        // A lock that cannot be taken is nothing left to decode for.
                        Err(_) => false,
                    }
                };

                // A pass that read the file to its end says how long it is, which is a count a
                // player may be waiting on with nothing left in its queue (see `push_streamed_frame`).
                if !cancelled && !failed && stop_at.is_none() {
                    crate::app::seam::wake_preview_loop();
                }

                if !replay {
                    break;
                }
                // Whatever the pass that ended was, the one that follows begins the file
                // at its first frame.
                is_first_pass = false;
            }

            // **A run is the file entire only when a pass decoded it whole and nothing was given
            // back.** A cancelled pass, a failed one and one that ended after a release all leave the
            // player short of the file, and reading any of them as "all frames loaded" is the lie
            // that made a run of the file's tail wrap round to its own first frame for ever.
            if decoded_whole {
                loaded_flag_clone.store(true, Ordering::Release);
                // The run in the player's hands is the file entire from here, and a player waiting
                // for the rest of it is a wait to end (see `push_streamed_frame`).
                crate::app::seam::wake_preview_loop();
            }
        }));
    });

    Some(MediaData {
        frames: initial_frames,
        shared_frames: Some(shared),
        all_frames_loaded: Some(loaded_flag),
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::AnimatedApng,
        stream_cancel: Some(cancel),
        video_process: None,
        loading_start: Some(Instant::now()),
        text_state: None,
        audio_scale: None,
        animation: AnimationPlayback::detected(path),
        paused: false,
        shown_for_the_hand: None,
    })
}

pub(super) fn decode_webp_animation_frame_to_image(
    bgra: &[u8],
    orig_width: u32,
    orig_height: u32,
    target_width: u32,
    target_height: u32,
    delay_ms: u32,
) -> Option<ImageFrame> {
    let expected_bgra = orig_width as usize * orig_height as usize * 4;
    if bgra.len() != expected_bgra {
        return None;
    }

    let pixels = if target_width == orig_width && target_height == orig_height {
        bgra.to_vec()
    } else if frame_resize_filter(orig_width, orig_height, target_width, target_height)
        == image::imageops::FilterType::Nearest
    {
        // **A shrink is the nearest pick of the source pixel each target pixel lands on**, and the
        // four bytes of a pixel move together, so libwebp's own buffer is read straight into the
        // frame: the RGBA copy of it and the swap back were two buffers a frame of every large
        // animation paid for, for a change of channels nothing here looks at.
        nearest_shrink(bgra, orig_width, orig_height, target_width, target_height)
    } else {
        // **A `Triangle` filter weights each of the four byte lanes on its own**, so a frame resized
        // as four-byte pixels is bit for bit the resize of its RGBA copy and the swap back to BGRA —
        // the alpha lane included, which is the fourth byte in both spellings.
        let img = image::RgbaImage::from_raw(orig_width, orig_height, bgra.to_vec())?;
        image::imageops::resize(
            &img,
            target_width,
            target_height,
            image::imageops::FilterType::Triangle,
        )
        .into_raw()
    };

    Some(ImageFrame::new(
        pixels,
        target_width,
        target_height,
        delay_ms,
    ))
}

/// The nearest-neighbour pick of `orig_width` by `orig_height` BGRA pixels into a box of
/// `target_width` by `target_height`: each target pixel takes the source pixel its centre falls
/// in, and the source offsets of a column and a row are worked out once for the whole frame.
fn nearest_shrink(
    bgra: &[u8],
    orig_width: u32,
    orig_height: u32,
    target_width: u32,
    target_height: u32,
) -> Vec<u8> {
    let last_column = u64::from(orig_width).saturating_sub(1);
    let last_row = u64::from(orig_height).saturating_sub(1);
    let columns: Vec<usize> = (0..u64::from(target_width))
        .map(|x| {
            let source = (2 * x + 1) * u64::from(orig_width) / (2 * u64::from(target_width));
            source.min(last_column) as usize * 4
        })
        .collect();
    let rows: Vec<usize> = (0..u64::from(target_height))
        .map(|y| {
            let source = (2 * y + 1) * u64::from(orig_height) / (2 * u64::from(target_height));
            source.min(last_row) as usize * u64::from(orig_width) as usize * 4
        })
        .collect();

    let row_bytes = columns.len() * 4;
    let mut pixels = vec![0u8; row_bytes * rows.len()];
    for (row, source_row) in rows.iter().enumerate() {
        let out = &mut pixels[row * row_bytes..][..row_bytes];
        for (column, source_column) in columns.iter().enumerate() {
            let source = source_row + source_column;
            out[column * 4..][..4].copy_from_slice(&bgra[source..][..4]);
        }
    }

    pixels
}

pub(super) fn load_animated_webp(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    cancel: Arc<AtomicBool>,
    resume_at: usize,
) -> Option<MediaData> {
    if cancel.load(Ordering::Acquire) {
        return None;
    }

    // The file is read whole — libwebp decodes from bytes rather than from a reader
    // of ours — so it is read under the budget like every other file a hover opens.
    let buffer = read_within_budget(path)?;
    let shared = Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    }));
    let shared_clone = Arc::clone(&shared);
    let loaded_flag = Arc::new(AtomicBool::new(false));
    let loaded_flag_clone = Arc::clone(&loaded_flag);
    let cancel_clone = Arc::clone(&cancel);
    let animation = AnimationPlayback::detected(path);
    // **The startup fill is decoded on the streaming thread, and the pass that follows carries on
    // from the decoder it stopped in.** libwebp's decoder borrows the bytes it decodes and keeps a
    // handle of its own, so it is made where it is used rather than handed over — and making it a
    // second time for the pass that follows is the file's head decoded again, which is the stall a
    // take-up paid on every large animation. What comes back over this channel is the answer the
    // caller shows; a sender dropped without a word is a file this app could not decode at all.
    let (startup_tx, startup_rx) = std::sync::mpsc::sync_channel::<Option<MediaData>>(1);
    std::thread::spawn(move || {
        // The queue is marked finished however this thread leaves, a panic inside the decoder
        // included (see `FrameStreamFinished`).
        let _finished = FrameStreamFinished {
            shared: Arc::clone(&shared_clone),
        };
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(move || {
            // The place in the file this decode begins at, which is the one a box change asked for —
            // and the file's first frame where that place is not one the file reaches (see below).
            let mut effective_resume_at = resume_at;
            // What the startup fill leaves behind: the iterator it stopped in, the frames the answer
            // begins at, how far into the file they are, and the timestamp it stopped at, which is
            // the delay of the frame after it.
            let mut startup_iterator;
            let mut initial_frames: Vec<Arc<ImageFrame>>;
            let mut file_index;
            let mut previous_timestamp;
            let mut reached_end;
            let mut nothing_to_play;
            let (mut orig_width, mut orig_height);
            let (mut target_width, mut target_height);

            loop {
                let decoder = match webp_animation::Decoder::new_with_options(
                    buffer.as_slice(),
                    webp_animation::DecoderOptions {
                        use_threads: true,
                        color_mode: webp_animation::ColorMode::Bgra,
                    },
                ) {
                    Ok(decoder) => decoder,
                    Err(_) => return,
                };

                // Frames are decoded at the animation's own size, and this reader is libwebp's
                // rather than the `image` crate's, so the budget is asked for by hand where every
                // decoder above is handed it.
                (orig_width, orig_height) = decoder.dimensions();
                if orig_width == 0 || orig_height == 0 {
                    return;
                }
                if frame_bytes_within_budget(orig_width, orig_height, 4).is_none() {
                    return;
                }

                (target_width, target_height) = scale_dimensions(
                    orig_width,
                    orig_height,
                    max_width,
                    max_height,
                    preview_scale,
                );
                if target_width == 0 || target_height == 0 {
                    return;
                }

                startup_iterator = Some(decoder.into_iter());
                initial_frames = Vec::new();
                let mut initial_bytes: usize = 0;
                previous_timestamp = 0i32;
                reached_end = false;
                file_index = 0usize;

                while initial_frames.len() < ANIMATION_STARTUP_FRAMES {
                    if cancel_clone.load(Ordering::Acquire) {
                        return;
                    }

                    let frame = match startup_iterator.as_mut().and_then(|frames| frames.next()) {
                        Some(frame) => frame,
                        None => {
                            reached_end = true;
                            break;
                        }
                    };

                    let timestamp = frame.timestamp();
                    let delay_ms = (timestamp - previous_timestamp).max(0) as u32;
                    previous_timestamp = timestamp;

                    // The frames before the resume are read through all the same — each one's
                    // timestamp is the next one's delay — and are not scaled into a box they are
                    // never drawn in.
                    if file_index < effective_resume_at {
                        file_index += 1;
                        continue;
                    }

                    let mut img = match decode_webp_animation_frame_to_image(
                        frame.data(),
                        orig_width,
                        orig_height,
                        target_width,
                        target_height,
                        delay_ms,
                    ) {
                        Some(img) => img,
                        None => return,
                    };
                    img.file_index = file_index;
                    file_index += 1;
                    initial_bytes = initial_bytes.saturating_add(img.pixels.len());
                    if initial_bytes > ANIMATION_RETAINED_BYTES {
                        return;
                    }
                    initial_frames.push(Arc::new(img));
                }

                // A place the file does not reach — one replaced under a pin, one that shrank — and a
                // file that ends within a frame of the place the decode began at are both a decode
                // with nothing after them, so the whole file is read from its first frame instead:
                // the install still lands on the place (see `keep_animation_place`).
                nothing_to_play =
                    initial_frames.is_empty() || (reached_end && initial_frames.len() <= 1);
                if !nothing_to_play || effective_resume_at == 0 {
                    break;
                }
                effective_resume_at = 0;
            }

            // A file with nothing to play at its own first frame is a picture this app has no run for.
            if nothing_to_play {
                return;
            }

            if reached_end {
                // A run read to its end is the whole of its file at this size; where the pin already
                // held another run of the same file, this one takes its places rather than standing
                // beside it (see `keep_animation_place`).
                let mut frames = initial_frames;
                frames.sort_by_key(|frame| frame.file_index);
                let _ = startup_tx.send(Some(MediaData {
                    frames,
                    shared_frames: None,
                    all_frames_loaded: None,
                    known_total_frames: None,
                    current_frame: 0,
                    last_frame_time: Instant::now(),
                    media_type: MediaType::AnimatedWebP,
                    stream_cancel: Some(Arc::clone(&cancel_clone)),
                    video_process: None,
                    loading_start: None,
                    text_state: None,
                    audio_scale: None,
                    animation,
                    paused: false,
                    shown_for_the_hand: None,
                }));
                return;
            }

            // The startup fill stopped after every frame it read from the place the decode began at
            // onward, so the pass it hands over begins counting there.
            let startup_frames = initial_frames.len();
            let skip_frames = effective_resume_at.saturating_add(startup_frames);
            let _ = startup_tx.send(Some(MediaData {
                frames: initial_frames,
                shared_frames: Some(Arc::clone(&shared_clone)),
                all_frames_loaded: Some(Arc::clone(&loaded_flag_clone)),
                known_total_frames: None,
                current_frame: 0,
                last_frame_time: Instant::now(),
                media_type: MediaType::AnimatedWebP,
                stream_cancel: Some(Arc::clone(&cancel_clone)),
                video_process: None,
                loading_start: Some(Instant::now()),
                text_state: None,
                audio_scale: None,
                animation,
                paused: false,
                shown_for_the_hand: None,
            }));

            // Whether the pass about to run is the one the startup fill handed over: it begins where
            // that fill stopped, at the decoder it stopped in, and every pass after it begins the file
            // at its first frame.
            let mut is_first_pass = true;
            // Whether the file's head — the frames before the place a box change asked the decode to
            // begin at — is in hand. A resumed pass owes it, and the pass that answers it ends where
            // that place begins: the frames after the place are the ones the decode already answered
            // with, and decoding them again would hold the file's tail twice (see the pass rule below).
            let mut head_done = effective_resume_at == 0;
            // Whether a pass has decoded the whole of the file with nothing given back, which is the
            // only thing that makes the run in the player's hands the file entire (see the pass rule
            // below).
            let mut decoded_whole = false;

            loop {
                // Where this pass begins in the file: the startup fill's own place on the pass it
                // handed over, and the file's first frame after it.
                let start = if is_first_pass { skip_frames } else { 0 };
                let head_pass = start == 0 && !head_done;
                let mut stop_at = head_pass.then_some(effective_resume_at);
                // **A run that has given frames back is played round out of the decoder's queue**, so
                // a head pass is not one to stop where the resumed one began: the pass that follows
                // begins at the file's first frame, and the head would be delivered a second time
                // before the tail was reached at all (see `head_done`).
                if stop_at.is_some() && frames_were_given_back(&shared_clone) {
                    stop_at = None;
                    head_done = true;
                }
                // The timestamp the startup fill stopped at is the one the pass it handed over begins
                // from; a pass that opens the file at its first frame begins at nothing.
                let mut pass_timestamp = if is_first_pass {
                    previous_timestamp
                } else {
                    0i32
                };
                let frames = if is_first_pass {
                    match startup_iterator.take() {
                        Some(frames) => frames,
                        None => break,
                    }
                } else {
                    let options = webp_animation::DecoderOptions {
                        use_threads: true,
                        color_mode: webp_animation::ColorMode::Bgra,
                    };
                    match webp_animation::Decoder::new_with_options(buffer.as_slice(), options) {
                        Ok(decoder) => decoder.into_iter(),
                        Err(_) => break,
                    }
                };

                let mut cancelled = false;
                let mut failed = false;
                // How many frames of the file the pass has read, which is the file's length once it
                // has read them all: the frames the startup fill read are the count it starts from —
                // a pass begun past the last frame is a file that long and no longer (see
                // `StreamedFrames::total_frames`).
                let mut passed_frames = start;

                for (index, frame) in frames.enumerate() {
                    if cancel_clone.load(Ordering::Acquire)
                        || !await_frame_queue_room(&shared_clone, &cancel_clone)
                    {
                        cancelled = true;
                        break;
                    }

                    let timestamp = frame.timestamp();
                    let delay_ms = (timestamp - pass_timestamp).max(0) as u32;
                    pass_timestamp = timestamp;

                    // The index a frame has from the file's first frame is the place this pass begins
                    // at and the count of frames read since.
                    let frame_index = start.saturating_add(index);
                    passed_frames = frame_index.saturating_add(1);
                    match decode_webp_animation_frame_to_image(
                        frame.data(),
                        orig_width,
                        orig_height,
                        target_width,
                        target_height,
                        delay_ms,
                    ) {
                        Some(mut img) => {
                            img.file_index = frame_index;
                            push_streamed_frame(&shared_clone, img);
                        }
                        // A frame the decoder cannot hand over is a pass with nothing after it: the
                        // frames it did answer are the queue's, and no second pass is run for it (see
                        // `failed`).
                        None => {
                            failed = true;
                            break;
                        }
                    }
                    // The head pass ends where the resumed one began, the frames between being the ones
                    // it already answered with (see `head_done`) — unless the run has given frames back,
                    // where the pass that follows begins at the file's first frame and would deliver
                    // the head again before it reached the tail: it carries straight on instead, so the
                    // file plays round once and in order.
                    if stop_at.is_some_and(|stop| frame_index.saturating_add(1) >= stop) {
                        if frames_were_given_back(&shared_clone) {
                            stop_at = None;
                            head_done = true;
                        } else {
                            break;
                        }
                    }
                }

                if head_pass {
                    head_done = true;
                }

                // Whether the file has to be decoded again is settled under the same
                // lock the player takes before it gives frames back, so that a release
                // and the end of a pass cannot pass each other: whichever happens
                // first, the other sees it. A pass that ends after frames were given
                // back is one to run again. So is a pass that began part-way through
                // the file and ran to its end: it began where a box change asked
                // the decode to begin, which leaves the file's head undecoded, so it is
                // always followed by the pass that begins at the first frame — and the
                // two passes together leave the whole of the file in the player's hands,
                // the tail the decode began at and the head it left undecoded. A pass
                // that began at the first frame and gave nothing back is the one that
                // leaves every frame in the player's hands: the file is its own memory
                // from there, and no frame of it is ever decoded again.
                // A pass that began at the place `resume_at` asked the decode to begin is the one
                // the startup fill handed over; the frames the startup answer already holds are that
                // fill's own, and carrying on after them is not beginning part-way through the file.
                let began_part_way = is_first_pass && effective_resume_at > 0;
                // **A pass that was cancelled or failed is not one to run again.** A released run
                // asks for the file to be decoded again and again, and a file whose frames stop
                // decoding would spin on the spot — a whole file re-read per pass, for frames that
                // never arrive — and a pass that stopped short of the file is not one that leaves the
                // run in hand the file entire either (see `decoded_whole`).
                let replay = if cancelled || failed {
                    false
                } else {
                    match shared_clone.lock() {
                        Ok(mut streamed) => {
                            // **A pass that read the file to its end says how long the file is**,
                            // whatever it does with the frames it answered: a run a take-up inherited
                            // from its hover holds every place of the file the moment this pass ends,
                            // and only the count says so before the pass that sharpens the file's head
                            // has run (see `MediaData::has_all_file_frames`). A pass that stopped at a
                            // place was not reading to the end, and one that was cancelled or failed
                            // has read a fragment of no meaning to the file's length.
                            if stop_at.is_none() {
                                streamed.total_frames = Some(passed_frames);
                            }
                            if streamed.released || began_part_way {
                                true
                            } else {
                                streamed.decoded = true;
                                decoded_whole = true;
                                false
                            }
                        }
                        // A lock that cannot be taken is nothing left to decode for.
                        Err(_) => false,
                    }
                };

                // A pass that read the file to its end says how long it is, which is a count a
                // player may be waiting on with nothing left in its queue (see `push_streamed_frame`).
                if !cancelled && !failed && stop_at.is_none() {
                    crate::app::seam::wake_preview_loop();
                }

                if !replay {
                    break;
                }
                // Whatever the pass that ended was, the one that follows begins the file
                // at its first frame.
                is_first_pass = false;
            }

            // **A run is the file entire only when a pass decoded it whole and nothing was given
            // back.** A cancelled pass, a failed one and one that ended after a release all leave the
            // player short of the file, and reading any of them as "all frames loaded" is the lie
            // that made a run of the file's tail wrap round to its own first frame for ever.
            if decoded_whole {
                loaded_flag_clone.store(true, Ordering::Release);
                // The run in the player's hands is the file entire from here, and a player waiting
                // for the rest of it is a wait to end (see `push_streamed_frame`).
                crate::app::seam::wake_preview_loop();
            }
        }));
    });

    startup_rx.recv().ok().flatten()
}

/// An AVIF or HEIF image sequence, played through the media engine Windows has.
///
/// This is a *decode* of the sequence, not the video path: frames are pulled synchronously
/// and handed to the same queue every other animation is, so a moving `.avif` behaves like
/// a moving `.gif` — it keeps the animated scale, the sliding window, and the picture's
/// gate — rather than becoming a video the moment it moves. That is a deliberate choice:
/// the alternative is a preview that changes kind the moment the file turns out to
/// animate, and the user is looking at a picture.
///
/// The media engine is asked for a sequence it may not have a demuxer for, and the AV1 and
/// HEVC codecs may not be installed, so every failure here is `None` — and `None` means the
/// still path draws the first frame, which is what this app did before any of it existed.
/// Nothing about a moving picture is a reason to show nothing at all (see
/// `heif_sequence`).
pub(super) fn load_animated_heif(
    path: &Path,
    max_width: u32,
    max_height: u32,
    _preview_scale: PreviewScale,
    cancel: Arc<AtomicBool>,
    _resume_at: usize,
) -> Option<MediaData> {
    if cancel.load(Ordering::Acquire) {
        return None;
    }

    let sequence = heif_sequence::decode_sequence(path, max_width, max_height, &cancel)?;

    if sequence.frames.len() <= 1 {
        // One frame is a picture, not an animation: the animated reader is turned down for
        // it and the still path draws it, exactly as it does for a `.gif` with one frame.
        return None;
    }

    let mut frames = Vec::with_capacity(sequence.frames.len());
    // The whole sequence is decoded here and nothing is streamed, so a decode begun at a place in the
    // file would be a second read for frames already in hand: every frame is returned, carrying where
    // it is in the file, and the install lands on the place among them (see `keep_animation_place`).
    for (file_index, (pixels, delay_ms)) in sequence.frames.into_iter().enumerate() {
        let mut frame = ImageFrame::new(pixels, sequence.width, sequence.height, delay_ms);
        frame.file_index = file_index;
        frames.push(Arc::new(frame));
    }

    Some(MediaData {
        frames,
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::AnimatedHeif,
        stream_cancel: Some(cancel),
        video_process: None,
        loading_start: None,
        text_state: None,
        audio_scale: None,
        animation: AnimationPlayback::detected(path),
        paused: false,
        shown_for_the_hand: None,
    })
}

/// An animated JPEG XL, read by `jxl-oxide`.
///
/// Where every other animation here is streamed, this one is decoded whole: the delays
/// live in the codestream's image header, so the frame count and every frame's hold are
/// known before a single pixel is rendered, and there is nothing to learn after the first
/// frame that would be worth opening the preview early for. So there is no queue and no
/// decoder thread, and the bounds that hold here are its own rather than the sliding
/// window's — which does not reach this path at all, it is the streaming path's, and a
/// `MediaData` with no queue behind it never releases anything.
pub(super) fn load_animated_jxl(
    path: &Path,
    max_width: u32,
    max_height: u32,
    _preview_scale: PreviewScale,
    cancel: Arc<AtomicBool>,
    _resume_at: usize,
) -> Option<MediaData> {
    if cancel.load(Ordering::Acquire) {
        return None;
    }

    // The sequence is opened once, and the timing is read off it before a single pixel is
    // rendered: a file that is not a sequence is settled here without a frame being decoded, and
    // every keyframe of one that is is rendered out of this one decode of the codestream rather
    // than out of a read and a parse of the file per frame (see `jxl_image::Animation`).
    let sequence = jxl_image::animation(path)?;
    let (orig_width, orig_height) = sequence.size();

    if sequence.keyframes() <= 1 {
        return None;
    }
    if orig_width == 0 || orig_height == 0 {
        return None;
    }
    frame_bytes_within_budget(orig_width, orig_height, 4)?;

    // `jxl-oxide` has no scaler of its own, so the frame is decoded whole and the bound
    // is a refusal rather than a target: a picture larger than the box is not shown at a
    // smaller size here, it is not shown. What the other decoders spend a filter on, this
    // one spends a return of `None` on.
    if orig_width > max_width || orig_height > max_height {
        return None;
    }

    // Everything is held at once, so the total is what has to be bounded rather than any
    // one frame. A thousand-frame sequence at a size that fits a display is gigabytes, and
    // there is no window to release them through: the preview holds them until the next
    // hover replaces the whole `MediaData`. So this is refused, and refused the same way
    // a file over the decode budget is — a first frame is the right answer for it, and the
    // still path gives exactly that.
    let frame_bytes = usize::try_from(orig_width)
        .ok()
        .and_then(|width| width.checked_mul(usize::try_from(orig_height).ok()?))
        .and_then(|pixels| pixels.checked_mul(4))?;
    let retained = frame_bytes.checked_mul(sequence.keyframes())?;
    if retained > ANIMATION_RETAINED_BYTES {
        return None;
    }

    let mut frames = Vec::with_capacity(sequence.keyframes());
    let mut retained = 0usize;
    for (index, delay_ms) in sequence.delays_ms().iter().copied().enumerate() {
        if cancel.load(Ordering::Acquire) {
            return None;
        }

        let pixels = sequence.keyframe(index)?;
        retained = retained.saturating_add(pixels.len());
        if retained > ANIMATION_RETAINED_BYTES {
            return None;
        }

        // The same floor every other animation here applies, and for the same reason: a
        // frame's own duration is whatever the file says, and a file saying zero — or a
        // still timebase, which is zero too — is a frame the playhead would advance
        // through as fast as the message pump allows, spinning the render loop on a
        // picture that never appears to change.
        // Every frame of the file is decoded here, so each carries its own place in it and the
        // install lands on the one the pin was at (see `keep_animation_place`).
        let mut frame = ImageFrame::new(
            pixels,
            orig_width,
            orig_height,
            delay_ms.max(MIN_ANIMATION_FRAME_DELAY_MS),
        );
        frame.file_index = index;
        frames.push(Arc::new(frame));
    }

    Some(MediaData {
        frames,
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::AnimatedJxl,
        stream_cancel: Some(cancel),
        video_process: None,
        loading_start: None,
        text_state: None,
        audio_scale: None,
        animation: AnimationPlayback::detected(path),
        paused: false,
        shown_for_the_hand: None,
    })
}
