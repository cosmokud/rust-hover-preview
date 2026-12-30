//! Animated picture decoders: GIF, APNG and WebP stream frames from a decoder thread (startup fill +
//! replay passes); HEIF and JXL decode the whole file into one frame list. Each kind applies its own
//! frame-delay floor and retained-bytes budget.

use super::*;

/// Block a decoder thread until the stream queue has room, or `cancel` is set.
/// CONTRACT: true when queued frames < `ANIMATION_QUEUE_FRAMES` (also on lock poison); false when cancelled. Polls every 5 ms.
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

/// Drop guard that marks the stream thread finished (`StreamedFrames::finished`) on every exit:
/// EOF, cancel, error or caught decoder panic.
///
/// WHY Drop: a plain statement at thread end is skipped by an unwinding panic, leaving the spinner
/// waiting forever for frames of a dead decoder (see `src/ui/preview_window/media_types.rs::StreamedFrames::finished`).
struct FrameStreamFinished {
    shared: Arc<Mutex<StreamedFrames>>,
}

impl Drop for FrameStreamFinished {
    fn drop(&mut self) {
        // GOTCHA: recover a poisoned lock (`into_inner`): a decoder panic may have poisoned this mutex, and
        // the guard exists exactly for that path.
        let mut streamed = self
            .shared
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        streamed.finished = true;
    }
}

/// Whether the player has released played frames (`released` is sticky true once set): the run then
/// plays round out of the decoder's queue instead of holding the whole file in memory.
/// CONTRACT: lock poison -> false (decoder thread already gone; treat run as not released).
fn frames_were_given_back(shared: &Arc<Mutex<StreamedFrames>>) -> bool {
    shared
        .lock()
        .map(|streamed| streamed.released)
        .unwrap_or(false)
}

/// Push one decoded frame onto the stream queue, and if the queue was empty wake the preview loop
/// (`src/app/seam.rs::wake_preview_loop`).
/// WHY: without the wake a frame pushed into an empty queue waits out the preview loop's timed wait
/// (`src/ui/preview_window/tick.rs::wait_before_the_next_tick`) before being drawn, stuttering for
/// no reason in the file.
fn push_streamed_frame(shared: &Arc<Mutex<StreamedFrames>>, img: ImageFrame) {
    let was_empty = match shared.lock() {
        Ok(mut streamed) => {
            let was_empty = streamed.queue.is_empty();
            streamed.queue.push_back(img);
            was_empty
        }
        // Lock poison: frame has no queue to go to.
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

    // INVARIANT: canvas is the GIF's own file-chosen size; `GifCanvas::new` enforces the decode budget
    // (`frame_bytes_within_budget(w, h, 4)`), bounding the main file-sized allocation here.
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
        // Frames before `resume_at` are still composited and disposed (GIF frames are patches of the
        // previous canvas) but not scaled: they are never drawn.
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
        // CONTRACT: empty startup answer at `resume_at > 0` (file shrank/replaced) retries from frame 0 so
        // `src/ui/preview_window/pin_install.rs::keep_animation_place` can land on the pin's place via
        // `file_index`; at `resume_at == 0` -> `None` (still path).
        if resume_at == 0 {
            return None;
        }
        return load_animated_gif(path, max_width, max_height, preview_scale, cancel, 0);
    }

    // CONTRACT: EOF within one frame of the resume place has nothing to play -> retry from frame 0 so
    // ids keep the place (`keep_animation_place`); at `resume_at == 0` one frame -> `None` (still path).
    if reached_end && initial_frames.len() <= 1 {
        if resume_at == 0 {
            return None;
        }
        return load_animated_gif(path, max_width, max_height, preview_scale, cancel, 0);
    }

    if reached_end {
        // Reached only if the startup fill hits EOF with >= 2 frames: with `ANIMATION_STARTUP_FRAMES == 2`,
        // EOF leaves len <= 1 and is handled above, so this branch is currently unreachable; if reached,
        // returns `initial_frames` as a finished run (no shared queue). `file_index` lets `keep_animation_place`
        // replace a prior run's places.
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
    // Startup fill consumed `resume_at + startup_frames` frames from this decoder; pass 1 continues
    // that same decoder and canvas (`skip_frames`) instead of reopening and re-decoding the head.
    let startup_frames = initial_frames.len();
    let skip_frames = resume_at.saturating_add(startup_frames);
    let mut startup_stream = Some((decoder, canvas));
    let path_clone = path.clone();
    let cancel_clone = Arc::clone(&cancel);
    std::thread::spawn(move || {
        // Drop guard marks the stream finished on every exit, caught panic included (see `FrameStreamFinished`).
        let _finished = FrameStreamFinished {
            shared: Arc::clone(&shared_clone),
        };
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(move || {
            // INVARIANT: pass 1 continues the startup decoder/iterator at `skip_frames`; later passes reopen the file at frame 0.
            let mut is_first_pass = true;
            // Head [0, resume_at) is owed only when `resume_at > 0`; the head pass stops at `resume_at` so the
            // tail (already answered) is not held twice. See the replay rule below.
            let mut head_done = resume_at == 0;
            // True once a pass ends with no release and the startup answer plus passes hold every frame
            // (replay stops at this point); only then are the player's frames the entire file in memory.
            let mut decoded_whole = false;

            loop {
                // Pass start in file frames: `skip_frames` on pass 1, 0 on every replay pass.
                let start = if is_first_pass { skip_frames } else { 0 };
                let head_pass = start == 0 && !head_done;
                let mut stop_at = head_pass.then_some(resume_at);
                // GOTCHA: if frames were released, the run replays from the decoder queue; the head pass must NOT
                // stop at `resume_at`, or the next pass from frame 0 would deliver the head again before the tail.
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

                    // Same dimensions as the startup budget-checked `GifCanvas::new`; `None` only if the config decode budget shrank below this canvas.
                    let Some(canvas) = GifCanvas::new(gif_width, gif_height) else {
                        break;
                    };
                    (dec, canvas)
                };
                // `file_index` is 0-based from the file's first frame: pass start + frames read since.
                let mut frame_idx = start;
                let mut cancelled = false;
                let mut failed = false;

                loop {
                    let frame = match dec.read_next_frame() {
                        Ok(Some(frame)) => frame,
                        Ok(None) => break,
                        // Read error ends this pass (`failed`); already queued frames stay, no replay.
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
                    // Head pass ends at `resume_at` (tail already answered); if frames were released, carry straight on
                    // through the tail so the next frame-0 pass does not re-deliver the head.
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

                // Replay decision under `shared` lock (same lock `release_played_frames` takes before setting
                // `released`), so a release and a pass end cannot pass each other:
                // - `released`: player gave frames back -> replay from frame 0 (sticky; keeps feeding the queue).
                // - `began_part_way`: pass 1 with `resume_at > 0` decoded only the tail; replay from frame 0 for
                //   the head. `resume_at == 0` startup answer already starts at frame 0 -> not part-way.
                // - else (no release, current pass not part-way): startup answer + passes now cover the whole
                //   file -> set `decoded`/`decoded_whole`, stop.
                let began_part_way = is_first_pass && resume_at > 0;
                // GOTCHA: cancelled/failed passes never replay: `released` is sticky, so a broken file would
                // otherwise spin re-reading forever; they also never set `decoded_whole`.
                let replay = if cancelled || failed {
                    false
                } else {
                    match shared_clone.lock() {
                        Ok(mut streamed) => {
                            // EOF pass (`stop_at.is_none()`, not cancelled/failed) records file length: a run inherited
                            // from hover holds every place before the head pass ends (see `MediaData::has_all_file_frames`).
                            // Partial/cancelled/failed passes record nothing.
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
                        // Lock poison: nothing left to decode for.
                        Err(_) => false,
                    }
                };

                // EOF pass wakes the loop: `total_frames` may now be known with an empty queue (see `push_streamed_frame`).
                if !cancelled && !failed && stop_at.is_none() {
                    crate::app::seam::wake_preview_loop();
                }

                if !replay {
                    break;
                }
                // Any replay pass reopens the file at frame 0.
                is_first_pass = false;
            }

            // INVARIANT: `all_frames_loaded` is set only when the no-release decode path completed with
            // startup answer + passes holding every frame. Cancelled/failed/released passes leave the player
            // short; treating them as "all frames loaded" made tail-only runs wrap to frame 0 forever.
            if decoded_whole {
                loaded_flag_clone.store(true, Ordering::Release);
                // Wake waiters: player now holds the whole file (see `push_streamed_frame`).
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

/// Send wrapper for the `image::Frames` iterator handed to a streaming thread.
///
/// WHY: `image::Frames` holds `Box<dyn Iterator<...>>` with no `Send` bound; the only iterator built
/// here (`apng_frames`) is `ApngDecoder<BufReader<File>>`, which is `Send`, but the box erases that.
struct ThreadFrames(image::Frames<'static>);

// SAFETY: the only `image::Frames` wrapped is from `apng_frames`: `ApngDecoder<BufReader<File>>`
// state is `png::Reader<BufReader<File>>` (file reader, row/scratch `Vec<u8>`, `TransformFn: Send +
// Sync`, enums/integers) plus `Option<RgbaImage>` buffers; no `Rc`, `Cell` or raw non-Send handle.
unsafe impl Send for ThreadFrames {}

/// Open an APNG frame iterator for `path` with `image_decode_limits()` applied at construction.
///
/// CONTRACT: each yielded `Frame` is the full RGBA canvas with blend/dispose already applied by
/// `image::ApngDecoder` (see `decode_apng_frame_to_image`); caller keeps no canvas.
pub(super) fn apng_frames(path: &Path) -> Option<image::Frames<'static>> {
    let file = File::open(path).ok()?;
    // Limits must be given at construction: a PNG reader retains the limits it was built with, and
    // every frame of the animation decodes through it.
    let decoder =
        image::codecs::png::PngDecoder::with_limits(BufReader::new(file), image_decode_limits())
            .ok()?;
    Some(decoder.apng().ok()?.into_frames())
}

/// APNG frame hold in ms from the exact `numer_denom_ms` ratio, truncated and floored at `MIN_ANIMATION_FRAME_DELAY_MS`.
/// CONTRACT: denominator 0 -> floor (prevents a zero-delay animation spinning the render loop).
pub(super) fn apng_frame_delay_ms(frame: &image::Frame) -> u32 {
    let (numerator, denominator) = frame.delay().numer_denom_ms();
    if denominator == 0 {
        return MIN_ANIMATION_FRAME_DELAY_MS;
    }
    (numerator / denominator).max(MIN_ANIMATION_FRAME_DELAY_MS)
}

/// Resize a full-canvas APNG RGBA frame to the target box (`frame_resize_filter`) and convert RGBA -> BGRA for `ImageFrame`.
/// CONTRACT: `source` is the full composited canvas (`apng_frames` already applied blend/dispose).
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

        // Frames before `resume_at` are still read (the decoder composites each onto the previous) but
        // skipped unscaled: they are never drawn.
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
        // CONTRACT: empty startup answer at `resume_at > 0` (file shrank/replaced) retries from frame 0 so
        // `src/ui/preview_window/pin_install.rs::keep_animation_place` can land on the pin's place via
        // `file_index`; at `resume_at == 0` -> `None` (still path).
        if resume_at == 0 {
            return None;
        }
        return load_animated_apng(path, max_width, max_height, preview_scale, cancel, 0);
    }

    // CONTRACT: EOF within one frame of the resume place has nothing to play -> retry from frame 0 so
    // ids keep the place (`keep_animation_place`); at `resume_at == 0` one frame -> `None` (still path).
    if reached_end && initial_frames.len() <= 1 {
        if resume_at == 0 {
            return None;
        }
        return load_animated_apng(path, max_width, max_height, preview_scale, cancel, 0);
    }

    if reached_end {
        // Reached only if the startup fill hits EOF with >= 2 frames: with `ANIMATION_STARTUP_FRAMES == 2`,
        // EOF leaves len <= 1 and is handled above, so this branch is currently unreachable; if reached,
        // returns `initial_frames` as a finished run (no shared queue). `file_index` lets `keep_animation_place`
        // replace a prior run's places.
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
    // Startup fill consumed `resume_at + startup_frames` frames from `frames_iter`; pass 1 continues
    // that same iterator (`ThreadFrames`, `skip_frames`) instead of reopening and re-decoding the head.
    let startup_frames = initial_frames.len();
    let skip_frames = resume_at.saturating_add(startup_frames);
    let (target_width, target_height) = target_size?;
    let mut startup_stream = Some(ThreadFrames(frames_iter));

    let path_clone = path.clone();
    let cancel_clone = Arc::clone(&cancel);
    std::thread::spawn(move || {
        // Drop guard marks the stream finished on every exit, caught panic included (see `FrameStreamFinished`).
        let _finished = FrameStreamFinished {
            shared: Arc::clone(&shared_clone),
        };
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(move || {
            // INVARIANT: pass 1 continues the startup decoder/iterator at `skip_frames`; later passes reopen the file at frame 0.
            let mut is_first_pass = true;
            // Head [0, resume_at) is owed only when `resume_at > 0`; the head pass stops at `resume_at` so the
            // tail (already answered) is not held twice. See the replay rule below.
            let mut head_done = resume_at == 0;
            // True once a pass ends with no release and the startup answer plus passes hold every frame
            // (replay stops at this point); only then are the player's frames the entire file in memory.
            let mut decoded_whole = false;

            loop {
                // Pass start in file frames: `skip_frames` on pass 1, 0 on every replay pass.
                let start = if is_first_pass { skip_frames } else { 0 };
                let head_pass = start == 0 && !head_done;
                let mut stop_at = head_pass.then_some(resume_at);
                // GOTCHA: if frames were released, the run replays from the decoder queue; the head pass must NOT
                // stop at `resume_at`, or the next pass from frame 0 would deliver the head again before the tail.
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
                // Frames of the file read by this pass (starts at `start`); at EOF this is the file length
                // (see `StreamedFrames::total_frames`). A pass begun past the last frame reports that many frames and no more.
                let mut passed_frames = start;
                // 0-based file index of each frame: pass start + count read in this pass.
                for (index, frame) in frames.enumerate() {
                    let frame = match frame {
                        Ok(frame) => frame,
                        // Read error ends this pass (`failed`); already queued frames stay, no replay.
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
                    // Head pass ends at `resume_at` (tail already answered); if frames were released, carry straight on
                    // through the tail so the next frame-0 pass does not re-deliver the head.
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

                // Replay decision under `shared` lock (same lock `release_played_frames` takes before setting
                // `released`), so a release and a pass end cannot pass each other:
                // - `released`: player gave frames back -> replay from frame 0 (sticky; keeps feeding the queue).
                // - `began_part_way`: pass 1 with `resume_at > 0` decoded only the tail; replay from frame 0 for
                //   the head. `resume_at == 0` startup answer already starts at frame 0 -> not part-way.
                // - else (no release, current pass not part-way): startup answer + passes now cover the whole
                //   file -> set `decoded`/`decoded_whole`, stop.
                let began_part_way = is_first_pass && resume_at > 0;
                // GOTCHA: cancelled/failed passes never replay: `released` is sticky, so a broken file would
                // otherwise spin re-reading forever; they also never set `decoded_whole`.
                let replay = if cancelled || failed {
                    false
                } else {
                    match shared_clone.lock() {
                        Ok(mut streamed) => {
                            // EOF pass (`stop_at.is_none()`, not cancelled/failed) records file length: a run inherited
                            // from hover holds every place before the head pass ends (see `MediaData::has_all_file_frames`).
                            // Partial/cancelled/failed passes record nothing.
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
                        // Lock poison: nothing left to decode for.
                        Err(_) => false,
                    }
                };

                // EOF pass wakes the loop: `total_frames` may now be known with an empty queue (see `push_streamed_frame`).
                if !cancelled && !failed && stop_at.is_none() {
                    crate::app::seam::wake_preview_loop();
                }

                if !replay {
                    break;
                }
                // Any replay pass reopens the file at frame 0.
                is_first_pass = false;
            }

            // INVARIANT: `all_frames_loaded` is set only when the no-release decode path completed with
            // startup answer + passes holding every frame. Cancelled/failed/released passes leave the player
            // short; treating them as "all frames loaded" made tail-only runs wrap to frame 0 forever.
            if decoded_whole {
                loaded_flag_clone.store(true, Ordering::Release);
                // Wake waiters: player now holds the whole file (see `push_streamed_frame`).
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
        // GOTCHA: `frame_resize_filter` picks Nearest whenever neither target dimension exceeds source.
        // All 4 bytes of a pixel move together, so libwebp's BGRA buffer is copied straight into the
        // frame: no RGBA copy + swap back (two buffers per frame of every large animation).
        nearest_shrink(bgra, orig_width, orig_height, target_width, target_height)
    } else {
        // WHY no channel swap: `image::imageops::resize` with `Triangle` filters each of the 4 byte lanes
        // independently, and alpha is byte 4 in both BGRA and RGBA; resizing BGRA bytes as `RgbaImage`
        // equals resizing the RGBA copy and swapping back, bit for bit.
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

/// Nearest-neighbour resample of `orig_width` x `orig_height` BGRA pixels into `target_width` x `target_height`.
/// UNIT: 4 bytes/pixel (copies whole 4-byte pixels); source coord for output i is `((2*i+1)*orig / (2*target)).min(orig-1)`; column and row byte offsets precomputed once.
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

    // libwebp decodes from a byte buffer, not a `Read`; read the whole file under the config decode
    // budget (`read_within_budget`) like every other hover file.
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
    // WHY startup fill is on the streaming thread: `webp_animation::Decoder<'a>` borrows `buffer` and
    // owns a libwebp handle, so it is created inside this thread and its iterator continues into pass 1
    // (no re-decoding the startup frames, the old stall on large animations). The channel carries the
    // shown answer; any failure/cancel/nothing-to-play returns early -> sender dropped -> `None` (caller
    // falls back to the still path unless cancelled).
    let (startup_tx, startup_rx) = std::sync::mpsc::sync_channel::<Option<MediaData>>(1);
    std::thread::spawn(move || {
        // Drop guard marks the stream finished on every exit, caught panic included (see `FrameStreamFinished`).
        let _finished = FrameStreamFinished {
            shared: Arc::clone(&shared_clone),
        };
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(move || {
            // Decode start place from a box change; retried at frame 0 below if not reachable (file
            // shrank/replaced) or if nothing would play from it.
            let mut effective_resume_at = resume_at;
            // State shared by the startup fill, retry loop and streaming pass: the iterator it stopped in,
            // initial frames, `file_index` (how far into the file they are), `previous_timestamp` (last
            // startup frame's timestamp = delay base for the next frame), plus reached_end/nothing_to_play/dims.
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

                // libwebp has no `image::Limits`; enforce the same per-frame decode budget by hand
                // (`frame_bytes_within_budget`), before scaling.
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

                    // Frames before the resume are still stepped (their timestamps give the next frame's delay)
                    // but not scaled: they are never drawn.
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

                // CONTRACT: unreachable resume place (file replaced/shrank) or EOF within one frame of it ->
                // retry whole file from frame 0 so `keep_animation_place` lands the place; at 0 this is a file
                // with no run -> `None` (still path).
                nothing_to_play =
                    initial_frames.is_empty() || (reached_end && initial_frames.len() <= 1);
                if !nothing_to_play || effective_resume_at == 0 {
                    break;
                }
                effective_resume_at = 0;
            }

            // CONTRACT: nothing playable even from frame 0 -> return without sending -> `None` (still path).
            if nothing_to_play {
                return;
            }

            if reached_end {
                // Reached only if the startup fill hits EOF with >= 2 frames: with `ANIMATION_STARTUP_FRAMES == 2`,
                // EOF leaves len <= 1 and is handled above, so this branch is currently unreachable; if reached,
                // returns `initial_frames` as a finished run (no shared queue). `file_index` lets `keep_animation_place`
                // replace a prior run's places.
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

            // Startup fill consumed `effective_resume_at + initial_frames.len()` frames; pass 1 continues the
            // same iterator at `skip_frames`.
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

            // INVARIANT: pass 1 continues the startup decoder/iterator at `skip_frames`; later passes reopen the file at frame 0.
            let mut is_first_pass = true;
            // Head [0, resume_at) is owed only when `resume_at > 0`; the head pass stops at `resume_at` so the
            // tail (already answered) is not held twice. See the replay rule below.
            let mut head_done = effective_resume_at == 0;
            // True once a pass ends with no release and the startup answer plus passes hold every frame
            // (replay stops at this point); only then are the player's frames the entire file in memory.
            let mut decoded_whole = false;

            loop {
                // Pass start in file frames: `skip_frames` on pass 1, 0 on every replay pass.
                let start = if is_first_pass { skip_frames } else { 0 };
                let head_pass = start == 0 && !head_done;
                let mut stop_at = head_pass.then_some(effective_resume_at);
                // GOTCHA: if frames were released, the run replays from the decoder queue; the head pass must NOT
                // stop at `resume_at`, or the next pass from frame 0 would deliver the head again before the tail.
                if stop_at.is_some() && frames_were_given_back(&shared_clone) {
                    stop_at = None;
                    head_done = true;
                }
                // Delay base for this pass: startup fill's last timestamp on pass 1, 0 when reopening at frame 0.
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
                // Frames of the file read by this pass (starts at `start`); at EOF this is the file length
                // (see `StreamedFrames::total_frames`). A pass begun past the last frame reports that many frames and no more.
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

                    // 0-based file index: pass start + count read in this pass.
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
                        // Decode failure ends this pass (`failed`); already queued frames stay, no replay.
                        None => {
                            failed = true;
                            break;
                        }
                    }
                    // Head pass ends at `resume_at` (tail already answered); if frames were released, carry straight on
                    // through the tail so the next frame-0 pass does not re-deliver the head.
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

                // Replay decision under `shared` lock (same lock `release_played_frames` takes before setting
                // `released`), so a release and a pass end cannot pass each other:
                // - `released`: player gave frames back -> replay from frame 0 (sticky; keeps feeding the queue).
                // - `began_part_way`: pass 1 with `resume_at > 0` decoded only the tail; replay from frame 0 for
                //   the head. `resume_at == 0` startup answer already starts at frame 0 -> not part-way.
                // - else (no release, current pass not part-way): startup answer + passes now cover the whole
                //   file -> set `decoded`/`decoded_whole`, stop.
                let began_part_way = is_first_pass && effective_resume_at > 0;
                // GOTCHA: cancelled/failed passes never replay: `released` is sticky, so a broken file would
                // otherwise spin re-reading forever; they also never set `decoded_whole`.
                let replay = if cancelled || failed {
                    false
                } else {
                    match shared_clone.lock() {
                        Ok(mut streamed) => {
                            // EOF pass (`stop_at.is_none()`, not cancelled/failed) records file length: a run inherited
                            // from hover holds every place before the head pass ends (see `MediaData::has_all_file_frames`).
                            // Partial/cancelled/failed passes record nothing.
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
                        // Lock poison: nothing left to decode for.
                        Err(_) => false,
                    }
                };

                // EOF pass wakes the loop: `total_frames` may now be known with an empty queue (see `push_streamed_frame`).
                if !cancelled && !failed && stop_at.is_none() {
                    crate::app::seam::wake_preview_loop();
                }

                if !replay {
                    break;
                }
                // Any replay pass reopens the file at frame 0.
                is_first_pass = false;
            }

            // INVARIANT: `all_frames_loaded` is set only when the no-release decode path completed with
            // startup answer + passes holding every frame. Cancelled/failed/released passes leave the player
            // short; treating them as "all frames loaded" made tail-only runs wrap to frame 0 forever.
            if decoded_whole {
                loaded_flag_clone.store(true, Ordering::Release);
                // Wake waiters: player now holds the whole file (see `push_streamed_frame`).
                crate::app::seam::wake_preview_loop();
            }
        }));
    });

    startup_rx.recv().ok().flatten()
}

/// AVIF/HEIF image sequence decoded whole by Media Foundation's `IMFSourceReader`
/// (`src/readers/heif_sequence.rs::decode_sequence`).
///
/// WHY not the video path: frames come back as `ImageFrame`s with `MediaType::AnimatedHeif`, so a
/// moving `.avif` stays an animation (`is_animation` true) rather than turning into a video when it
/// moves. `_preview_scale` is unused: `decode_sequence` fits to `max_width` x `max_height`.
///
/// CONTRACT: any failure returns `None` (MF may lack the demuxer or AV1/HEVC codec), so the caller
/// falls back to the still path (`src/ui/preview_window/load.rs::load_static_image` ->
/// `src/readers/wic_image.rs`) rather than showing nothing.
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
        // Defensive: `decode_sequence` already returns None for <2 frames. One frame is a still (still
        // path), same rule as GIF/APNG/WebP at `resume_at == 0`.
        return None;
    }

    let mut frames = Vec::with_capacity(sequence.frames.len());
    // INVARIANT: all frames returned with their `file_index`; `_resume_at` is ignored because a resumed
    // decode would re-read frames already in hand. `keep_animation_place` lands the pin's place via `file_index`.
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

/// Animated JPEG XL, decoded whole by `jxl-oxide` (`src/readers/jxl_image.rs::Animation`).
///
/// WHY whole, not streamed (as are GIF/APNG/WebP; HEIF is also whole): frame count and every hold
/// live in the codestream image header, so `jxl_image::animation` knows them before rendering a
/// pixel and there is nothing later worth opening early for. No queue, no decoder thread.
///
/// INVARIANT: `shared_frames: None` means `MediaData::release_played_frames` never releases (sliding
/// window is streaming-only); all frames stay until the next hover replaces `MediaData`, so totals
/// are bounded by `ANIMATION_RETAINED_BYTES`.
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

    // `jxl_image::animation` reads the file once under `read_within_budget` and parses timing/size
    // before any render: non-sequence -> `None` here without decoding a frame; all keyframes render
    // from that one `JxlImage` rather than re-reading/re-parsing per frame (see `jxl_image::Animation`).
    let sequence = jxl_image::animation(path)?;
    let (orig_width, orig_height) = sequence.size();

    if sequence.keyframes() <= 1 {
        return None;
    }
    if orig_width == 0 || orig_height == 0 {
        return None;
    }
    frame_bytes_within_budget(orig_width, orig_height, 4)?;

    // No scaling in this path: `jxl_image::Animation::keyframe` renders the full canvas at
    // `orig_width` x `orig_height`, so the box bound is a refusal (`None`) rather than a resize
    // target; a picture larger than the box is not shown here and falls back to the still path.
    if orig_width > max_width || orig_height > max_height {
        return None;
    }

    // INVARIANT: retained budget bounds the whole sequence, not one frame: upfront
    // `frame_bytes * keyframes`, then running `retained` after each render; over
    // `ANIMATION_RETAINED_BYTES` -> `None` -> still path. No release window exists without a queue.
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

        // UNIT: hold floored at `MIN_ANIMATION_FRAME_DELAY_MS` (as every animation here): a zero hold
        // (or zero timebase -> `ticks_to_ms` 0) would advance the playhead as fast as the message pump
        // allows and spin the render loop on an unchanging picture.
        // `file_index` = index from file frame 0; `keep_animation_place` lands the pin's place.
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
