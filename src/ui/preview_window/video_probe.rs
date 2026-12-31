//! Video geometry probing for the preview: header answers (frame shape, pixel aspect, duration,
//! subtitle streams, codec/fps, subtitle/attachment codec lists) and the cropdetect pass.
//!
//! Header answers come from one FFprobe pass (`probe_video_header`) on the FFmpeg route, or
//! from the media stack (`video_player::header`) on the native/mpv routes (FFprobe is mpv's
//! fallback). Cropdetect is FFmpeg-only and decodes frames, so it is its own child process.

use super::*;

// UNIT: cropdetect `limit` luma threshold (0..=255).
pub(super) const VIDEO_CROPDETECT_LIMIT: &str = "24";
// 8, not 16: common frame sizes (480/720/1080/1440/2160) are multiples of 8, so a whole frame
// floors to itself and `validate_detected_crop`'s zero-trim refusal rejects it. Round 16 floored
// 1080 to 1072; `VIDEO_CROP_MIN_AXIS_TRIM_PX` now rejects that too, but round 8 keeps the floor
// exact for whole frames in the first place.
pub(super) const VIDEO_CROPDETECT_ROUND: &str = "8";
// UNIT: frames decoded by the cropdetect pass (`-frames:v`).
pub(super) const VIDEO_CROPDETECT_FRAMES: &str = "48";
// UNIT: fraction of each source axis; a trim above 10% on either axis is rejected (e.g. a
// 2.40:1 letterbox's ~26% trim).
pub(super) const VIDEO_CROP_MAX_AXIS_TRIM_RATIO: f32 = 0.10;
// UNIT: raw frame pixels; max |left - right| and |top - bottom| trim asymmetry (off-centre
// tolerance).
pub(super) const VIDEO_CROP_MAX_ASYMMETRY_PX: i32 = 12;
// Trims below 16 px on both axes are codec padding (H.264 pads 1080 to 1088) or rounding, not a
// letterbox; at least one axis must be trimmed this much.
pub(super) const VIDEO_CROP_MIN_AXIS_TRIM_PX: u32 = 16;

/// Timeout for each FFprobe/cropdetect child waited under `wait_bounded`; a timed-out child is
/// killed and treated as no answer.
///
/// UNIT: seconds (10), matching `src/ui/preview_window/video_playback.rs::VIDEO_START_WAIT_SECS`
/// and the same order as cropdetect's `VIDEO_CROPDETECT_FRAMES` decoded 4K frames.
///
/// WHY: the video-probe `PendingLoad` is marked `awaiting_engine`, so
/// `src/ui/preview_window/media_data.rs::OFFICE_RENDER_WAIT_SECS` (25 s) is only a second line
/// behind this one; this bound keeps a hung probe from holding the hover/spinner for 25 s.
/// A timed-out header falls back to `engine_header` (`video_player::header`) on non-native
/// routes, else `Unmeasurable`; a timed-out cropdetect pass leaves the video placed without crop.
pub(super) const VIDEO_PROBE_TIMEOUT_SECS: u64 = 10;

/// Wait for `child` up to `timeout`: its `Output` on normal exit, `None` at the deadline.
///
/// CONTRACT: on `WAIT_TIMEOUT` the child is killed and reaped (`kill`, then `wait`) before
/// returning `None`; nothing is read from it. A cropdetect pass over a file whose frames it
/// cannot keep up with runs to EOF, so a hover that gave up must not leave it running.
/// On normal exit `wait_with_output` drains the pipes and reaps the child.
///
/// GOTCHA: callers fold empty/partial output (a killed child leaves a partial line) into
/// their no-answer arm. Callers adopt their children into the job object
/// (`engine_processes::adopt`) without disk records, so nothing here has a record to strike off.
pub(super) fn wait_bounded(mut child: Child, timeout: Duration) -> Option<Output> {
    let handle = HANDLE(child.as_raw_handle());
    let waited = unsafe { WaitForSingleObject(handle, timeout.as_millis() as u32) };

    if waited == WAIT_TIMEOUT {
        let _ = child.kill();
        let _ = child.wait();
        return None;
    }

    child.wait_with_output().ok()
}

/// One probe pass's header answer: frame shape/pixel aspect, duration, subtitle streams,
/// codec/fps, and subtitle/attachment codec lists.
///
/// WHY one `ffprobe` pass rather than separate shape/duration/subtitle reads: every pass pays
/// spawn, file open and its own hover deadline. Measured: two `ffprobe` passes side by side
/// 34–61 ms vs 31–51 ms for one carrying all three; neither could narrow streams (shape wants
/// video, subtitles want subtitle streams), so both walked the whole header.
///
/// `probe_video_header` fills this from FFprobe (no `-select_streams`, all needed fields);
/// `video_player::header` fills the native/mpv arms.
///
/// GOTCHA (mpv subtitles): the mpv arm deliberately runs no FFprobe subtitle pass — mpv draws
/// its own embedded/sidecar tracks (`mpv_args`: `--sub-auto=fuzzy` / `--sid=no --sub-auto=no`),
/// FFprobe is the only reader of subtitle streams (`video_player::header` exposes none), and
/// spawning it would re-couple every cold mpv hover to an FFmpeg install and slow it for a
/// copied-subtitle pipeline mpv never uses (`subtitle_files::request_extraction` is only called
/// on the ffplay launch arm, and `probe_the_geometry` forces `derived = None` for mpv). So the
/// common mpv header carries empty `subtitles`/`subtitle_codecs`/`attachment_codecs` by design;
/// only the `probe_video_header` fallback for a container the media stack cannot open fills them,
/// and even then no copy is resolved or extracted for mpv.
pub(super) struct VideoHeader {
    /// Width in pixels. CONTRACT: raw frame width on the FFprobe/mpv arms (apply `aspect` via
    /// `displayed_shape`); already the displayed shape on the native arm (`engine_header`,
    /// aspect pre-applied and forced to `(1, 1)`).
    pub(super) width: u32,
    pub(super) height: u32,
    /// Pixel aspect `(n, d)` stated by the file; `(1, 1)` when absent/unusable or on the native
    /// arm (which pre-applies it). A square-pixel file makes width/height the displayed shape.
    pub(super) aspect: (u32, u32),
    /// Playback length in seconds from the container/format; `None` when unstated.
    pub(super) duration: Option<f64>,
    /// Subtitle stream count + player-default subtitle-relative index; zeroed by
    /// `probe_the_geometry` when `subtitles_wanted()` is false; `SubtitleStreams::default()`
    /// (0/0) on the native/mpv arms.
    pub(super) subtitles: SubtitleStreams,
    /// Codec name per subtitle stream by subtitle-relative index, feeding
    /// `subtitle_files::extraction_args` (`-map 0:s:<i>`); one output per codec with a small
    /// form; empty on the native/mpv arms.
    pub(super) subtitle_codecs: Vec<String>,
    /// Codec name per container attachment in container attachment order, the index
    /// `-dump_attachment:t:<n>` counts in. Keeps every attachment in place (cover image
    /// included) so font indices stay the container's own; only `ttf`/`otf` are dumped
    /// (`subtitle_files::extraction_args`). Empty on the native/mpv arms.
    pub(super) attachment_codecs: Vec<String>,
    /// Display codec label of the first picture stream (`parse_video_stream_facts` on the
    /// FFprobe route, `video_player::header` on native/mpv), read by verbose caption facts
    /// (`pin_info.rs::PinInfo::capture_verbose` via `cached_video_stream_facts`).
    pub(super) codec: Option<String>,
    /// Frames per second of the first picture stream (average preferred, nominal fallback);
    /// `None` when unstated or `0/0`.
    pub(super) fps: Option<f64>,
}

/// Whether a film's subtitle tracks are wanted: `config.video_subtitles` (`Preview Settings →
/// Video → Subtitles`, default false via `DEFAULT_VIDEO_SUBTITLES`; poisoned lock -> default).
/// Off: probe omits subtitle-only entries, launch copies nothing out, player draws none.
pub(super) fn subtitles_wanted() -> bool {
    CONFIG
        .lock()
        .map(|config| config.video_subtitles)
        .unwrap_or(DEFAULT_VIDEO_SUBTITLES)
}

/// Read the header answers with one FFprobe pass: frame shape/aspect, duration, subtitle
/// streams, codec/fps, subtitle/attachment codec lists.
///
/// CONTRACT: `None` on spawn failure, `VIDEO_PROBE_TIMEOUT_SECS` timeout, or no parseable
/// first video stream (`parse_video_picture`).
/// ORDER: spawn, `engine_processes::adopt` into the job, then `wait_bounded`.
pub(super) fn probe_video_header(path: &PathBuf) -> Option<VideoHeader> {
    // Spawn first and adopt before waiting, unlike `Command::output` (which waits before a
    // caller can adopt): a probe left behind by a crash would otherwise keep reading a file
    // nobody waits for. `wait_bounded` kills at `VIDEO_PROBE_TIMEOUT_SECS`. stderr discarded.
    let child = engine_processes::hidden_command(
        codecs::ffprobe_program().unwrap_or_else(|| PathBuf::from("ffprobe")),
    )
        .args([
            "-v",
            "error",
            "-err_detect",
            "ignore_err",
            "-fflags",
            "+genpts+discardcorrupt+igndts",
            // No `-select_streams`: the pass wants two stream kinds (first video + subtitles)
            // and no ffprobe selector unions `v` and `s`; reading both from a whole-header dump
            // keeps it one pass (see `VideoHeader`).
            //
            // `width`/`height` print for every stream, so non-video streams emit `width=N/A`;
            // `parse_video_picture` therefore reads the first video stream, never the last pair.
            // `codec_name` rides along for extraction (`parse_stream_codecs`) and codec/fps
            // facts (`parse_video_stream_facts`), avoiding a second header read.
            // `sample_aspect_ratio` likewise prints `N/A` on non-video streams;
            // `parse_pixel_aspect` reads the first video stream's value.
            //
            // `stream_disposition=default` is the only subtitle-only entry, so `subtitles_wanted()`
            // gates just that. When off, `codec_type=subtitle` still prints for every stream, so
            // `probe_the_geometry` zeroes the subtitle answers itself (see `parse_subtitle_streams`).
            "-show_entries",
            if subtitles_wanted() {
                "stream=index,codec_type,codec_name,width,height,sample_aspect_ratio,r_frame_rate,avg_frame_rate:stream_disposition=default:format=duration"
            } else {
                "stream=index,codec_type,codec_name,width,height,sample_aspect_ratio,r_frame_rate,avg_frame_rate:format=duration"
            },
            "-of",
            "default=noprint_wrappers=1",
        ])
        .arg(path)
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .ok()?;

    engine_processes::adopt(child.id());

    let output = wait_bounded(child, Duration::from_secs(VIDEO_PROBE_TIMEOUT_SECS))?;
    let output_str = String::from_utf8_lossy(&output.stdout);

    let (width, height, duration) = parse_video_picture(&output_str)?;
    let (subtitle_codecs, attachment_codecs) = parse_stream_codecs(&output_str);
    let (codec, fps) = parse_video_stream_facts(&output_str);

    Some(VideoHeader {
        width,
        height,
        // Frame pair + ratio make the displayed shape; the ratio is read off the first video
        // stream only (`(1, 1)` = square pixel when unstated).
        aspect: parse_pixel_aspect(&output_str).unwrap_or((1, 1)),
        duration,
        subtitles: parse_subtitle_streams(&output_str),
        subtitle_codecs,
        attachment_codecs,
        codec,
        fps,
    })
}

/// Frame size of the first video stream and the format duration from a flat FFprobe answer.
///
/// CONTRACT: `width`/`height` are the raw frame's pixels (pixel aspect is `parse_pixel_aspect`'s
/// answer, applied later by `displayed_shape`); `None` unless the first video stream's width
/// and height both parse. `duration` is the format's `duration` line, `None` when unparseable,
/// `<= 0` or non-finite.
///
/// GOTCHA: every stream prints `width`/`height` (`N/A` for non-video), so only the first
/// `codec_type=video` stream is read. A last-pair parser would let a trailing subtitle's `N/A`
/// erase the picture and yield `Unmeasurable` (see `probe_the_geometry`).
pub(super) fn parse_video_picture(probe: &str) -> Option<(u32, u32, Option<f64>)> {
    let mut picture = None;
    let mut duration = None;

    // `wants_picture`: current stream is the first video stream; `seen_video`: one video stream
    // already passed. Kept apart so a second video stream is never read, and non-video streams'
    // `N/A` width/height never become the shape or erase a captured one.
    let mut wants_picture = false;
    let mut seen_video = false;
    let mut width = None;
    let mut height = None;

    for line in probe.lines() {
        let Some((key, value)) = line.trim().split_once('=') else {
            continue;
        };
        let value = value.trim();

        match key.trim() {
            // Stream boundary: flush a completed first-video pair before resetting width/height.
            // Only a video stream's numbers were taken, so a subtitle's `N/A` pair neither
            // becomes the shape nor erases one.
            "codec_type" => {
                if wants_picture && width.is_some() && height.is_some() {
                    picture = Some((width?, height?));
                }
                width = None;
                height = None;

                wants_picture = value == "video" && !seen_video;
                seen_video |= value == "video";
            }
            "width" if wants_picture => width = value.parse::<u32>().ok(),
            "height" if wants_picture => height = value.parse::<u32>().ok(),
            "duration" => {
                duration = value
                    .parse::<f64>()
                    .ok()
                    .filter(|value| *value > 0.0 && value.is_finite())
            }
            _ => {}
        }
    }

    // The last stream is never flushed by the line after it, so it is flushed here.
    if wants_picture && width.is_some() && height.is_some() {
        picture = Some((width?, height?));
    }

    let (width, height) = picture?;
    Some((width, height, duration))
}

/// Pixel aspect `(n, d)` stated by the first video stream of a flat FFprobe answer, or `None`
/// when unstated/`N/A`/unparseable or either part is `0`.
///
/// `sample_aspect_ratio` prints for every stream (`N/A` for non-video); only the first video
/// stream's line is read (`seen_video` rule). Caller defaults `None` to `(1, 1)` (square pixel:
/// frame shown as held).
pub(super) fn parse_pixel_aspect(probe: &str) -> Option<(u32, u32)> {
    let mut aspect = None;
    let mut wants_picture = false;
    let mut seen_video = false;

    for line in probe.lines() {
        let Some((key, value)) = line.trim().split_once('=') else {
            continue;
        };

        match key.trim() {
            // Same first-video-stream rule as the frame pair: a subtitle's `N/A` is not an
            // answer about the picture.
            "codec_type" => {
                wants_picture = value.trim() == "video" && !seen_video;
                seen_video |= value.trim() == "video";
            }
            "sample_aspect_ratio" if wants_picture => {
                aspect = value.trim().split_once(':').and_then(|(n, d)| {
                    let (n, d) = (n.trim().parse::<u32>().ok()?, d.trim().parse::<u32>().ok()?);
                    (n > 0 && d > 0).then_some((n, d))
                });
            }
            _ => {}
        }
    }

    aspect
}

/// Subtitle stream count and player-default track from a flat FFprobe answer.
///
/// CONTRACT: `first` is the subtitle-relative index of the first stream with
/// `DISPOSITION:default=1`, else 0, clamped to `count - 1` (0 when `count == 0`). Mirrors
/// FFmpeg's default-track resolution so an unchosen track survives a relaunch unchanged.
pub(super) fn parse_subtitle_streams(probe: &str) -> SubtitleStreams {
    let mut count = 0usize;
    let mut default = None;
    let mut last_is_subtitle = false;

    for line in probe.lines() {
        let Some((key, value)) = line.trim().split_once('=') else {
            continue;
        };
        match key.trim() {
            "codec_type" => {
                // Stream boundary: previous disposition is done. Counting `codec_type=subtitle`
                // lines yields the subtitle-relative index without relying on container `index`.
                last_is_subtitle = value.trim() == "subtitle";
                if last_is_subtitle {
                    count += 1;
                }
            }
            // Disposition belongs to the stream above it: only a subtitle stream may set the
            // default, or a default video stream would name a subtitle track in a file with no
            // subtitles.
            "DISPOSITION:default" if last_is_subtitle && value.trim() == "1" => {
                default = default.or(Some(count - 1));
            }
            _ => {}
        }
    }

    SubtitleStreams {
        count,
        first: default.unwrap_or(0).min(count.saturating_sub(1)),
    }
}

/// Subtitle codec names (subtitle-relative order) and attachment codec names (container
/// attachment order) from a flat FFprobe answer.
///
/// Subtitle-relative index is what `subtitle_files::extraction_args` (`-map 0:s:<i>`),
/// `DerivedSubtitles::track` and `video_launch::subtitle_filter`'s track selection count in.
/// Attachment order is what `-dump_attachment:t:<n>` counts in: cover-image and other
/// attachments keep their slots so font indices stay the container's own; only `ttf`/`otf` are
/// dumped (`subtitle_files::extraction_args`). Both lists come from the same pass as the shape.
///
/// GOTCHA: `codec_name` prints before its `codec_type` line, so it is held until that line
/// routes it; any other stream kind discards it. A subtitle/attachment with no `codec_name`
/// yields an empty string.
pub(super) fn parse_stream_codecs(probe: &str) -> (Vec<String>, Vec<String>) {
    let mut subtitles = Vec::new();
    let mut attachments = Vec::new();
    let mut codec = None;

    for line in probe.lines() {
        let Some((key, value)) = line.trim().split_once('=') else {
            continue;
        };

        match key.trim() {
            "codec_name" => codec = Some(value.trim().to_string()),
            "codec_type" => {
                match value.trim() {
                    "subtitle" => subtitles.push(codec.take().unwrap_or_default()),
                    "attachment" => attachments.push(codec.take().unwrap_or_default()),
                    _ => {}
                }
                codec = None;
            }
            _ => {}
        }
    }

    (subtitles, attachments)
}

/// Display codec label and frame rate of the first video stream from a flat FFprobe answer.
///
/// CONTRACT: `codec` = `video_codec_label(codec_name)` of the first `codec_type=video` stream
/// (`None` if missing/empty); `fps` = `avg_frame_rate` else `r_frame_rate` via
/// `parse_frame_rate` (`0/0`/`N/A` -> `None`). Rate lines are read only inside the first video
/// stream. GOTCHA: `codec_name` prints before `codec_type`; held until that line routes it.
pub(super) fn parse_video_stream_facts(probe: &str) -> (Option<String>, Option<f64>) {
    let mut held_codec = None;
    let mut codec = None;
    let mut r_rate = None;
    let mut avg_rate = None;
    let mut wants_video = false;
    let mut seen_video = false;

    for line in probe.lines() {
        let Some((key, value)) = line.trim().split_once('=') else {
            continue;
        };
        let value = value.trim();

        match key.trim() {
            "codec_name" => held_codec = Some(value.to_string()),
            "codec_type" => {
                wants_video = value == "video" && !seen_video;
                seen_video |= value == "video";
                if wants_video {
                    codec = held_codec
                        .take()
                        .filter(|name| !name.is_empty())
                        .map(|name| video_codec_label(&name));
                }
                held_codec = None;
            }
            "avg_frame_rate" if wants_video => avg_rate = parse_frame_rate(value),
            "r_frame_rate" if wants_video => r_rate = parse_frame_rate(value),
            _ => {}
        }
    }

    (codec, avg_rate.or(r_rate))
}

/// Parse an FFprobe frame rate (`24000/1001` or bare `30`) into frames per second; `None` for
/// unparseable/`N/A`/`0/0`, non-positive parts, or a non-finite result.
pub(super) fn parse_frame_rate(value: &str) -> Option<f64> {
    let (numerator, denominator) = match value.split_once('/') {
        Some((numerator, denominator)) => (
            numerator.trim().parse::<f64>().ok()?,
            denominator.trim().parse::<f64>().ok()?,
        ),
        None => (value.parse::<f64>().ok()?, 1.0),
    };
    if numerator <= 0.0 || denominator <= 0.0 {
        return None;
    }
    let rate = numerator / denominator;
    (rate.is_finite() && rate > 0.0).then_some(rate)
}

/// Human-readable label for an FFmpeg `codec_name` (`h264` -> `H.264`, `hevc`/`h265` -> `H.265`,
/// `mpeg4` -> `MPEG-4`, ...); unknown names are returned ASCII-uppercased (`weird_codec` ->
/// `WEIRD_CODEC`).
pub(super) fn video_codec_label(name: &str) -> String {
    match name {
        "h264" => "H.264".to_string(),
        "hevc" | "h265" => "H.265".to_string(),
        "vp8" => "VP8".to_string(),
        "vp9" => "VP9".to_string(),
        "av1" => "AV1".to_string(),
        "mpeg2video" => "MPEG-2".to_string(),
        "mpeg4" => "MPEG-4".to_string(),
        "prores" => "ProRes".to_string(),
        "wmv3" => "WMV3".to_string(),
        "vc1" => "VC-1".to_string(),
        "theora" => "Theora".to_string(),
        "mjpeg" => "MJPEG".to_string(),
        "dnxhd" => "DNxHD".to_string(),
        "flv1" => "FLV1".to_string(),
        "h263" => "H.263".to_string(),
        other => other.to_ascii_uppercase(),
    }
}

/// Parse the last `crop=W:H:X:Y` token of one cropdetect log line into a `VideoCrop`.
///
/// UNIT: pixels. CONTRACT: requires exactly four `u32` fields; `None` if the token is absent,
/// short, non-numeric or carries extra fields. `rfind` takes the last token on the line.
pub(super) fn parse_cropdetect_line(line: &str) -> Option<VideoCrop> {
    let idx = line.rfind("crop=")?;
    let token = line[idx + 5..]
        .split_whitespace()
        .next()
        .unwrap_or_default();
    let mut parts = token.split(':');
    let width: u32 = parts.next()?.parse().ok()?;
    let height: u32 = parts.next()?.parse().ok()?;
    let x: u32 = parts.next()?.parse().ok()?;
    let y: u32 = parts.next()?.parse().ok()?;
    if parts.next().is_some() {
        return None;
    }

    Some(VideoCrop {
        width,
        height,
        x,
        y,
    })
}

/// Whether a detected crop is a plausible letterbox/pillarbox inside a `src_w x src_h` frame.
///
/// CONTRACT: true only when all hold: non-zero size inside the source (`x + w <= src_w`,
/// `y + h <= src_h`); not the full frame (`trim_x > 0 || trim_y > 0`); each axis trimmed by at
/// most `VIDEO_CROP_MAX_AXIS_TRIM_RATIO` of that axis; at least one axis trimmed by
/// `VIDEO_CROP_MIN_AXIS_TRIM_PX` or more; left/right and top/bottom trims each within
/// `VIDEO_CROP_MAX_ASYMMETRY_PX` of each other. UNIT: raw frame pixels.
pub(super) fn validate_detected_crop(crop: VideoCrop, src_w: u32, src_h: u32) -> bool {
    if crop.width == 0 || crop.height == 0 || crop.width > src_w || crop.height > src_h {
        return false;
    }

    let right = crop.x.saturating_add(crop.width);
    let bottom = crop.y.saturating_add(crop.height);
    if right > src_w || bottom > src_h {
        return false;
    }

    let trim_left = crop.x as i32;
    let trim_top = crop.y as i32;
    let trim_right = src_w.saturating_sub(right) as i32;
    let trim_bottom = src_h.saturating_sub(bottom) as i32;
    let trim_x = src_w.saturating_sub(crop.width);
    let trim_y = src_h.saturating_sub(crop.height);

    if trim_x == 0 && trim_y == 0 {
        return false;
    }

    let trim_x_ratio = trim_x as f32 / src_w as f32;
    let trim_y_ratio = trim_y as f32 / src_h as f32;
    if trim_x_ratio > VIDEO_CROP_MAX_AXIS_TRIM_RATIO
        || trim_y_ratio > VIDEO_CROP_MAX_AXIS_TRIM_RATIO
    {
        return false;
    }

    if trim_x < VIDEO_CROP_MIN_AXIS_TRIM_PX && trim_y < VIDEO_CROP_MIN_AXIS_TRIM_PX {
        return false;
    }

    (trim_left - trim_right).abs() <= VIDEO_CROP_MAX_ASYMMETRY_PX
        && (trim_top - trim_bottom).abs() <= VIDEO_CROP_MAX_ASYMMETRY_PX
}

/// FFmpeg cropdetect filter args `cropdetect=<limit>:<round>:0` (`reset=0`).
/// UNIT: `round=8` px floors width/height; `limit=24` is the luma black threshold.
pub(super) fn video_cropdetect_filter() -> String {
    format!(
        "cropdetect={}:{}:0",
        VIDEO_CROPDETECT_LIMIT, VIDEO_CROPDETECT_ROUND
    )
}

/// Run FFmpeg cropdetect over up to `VIDEO_CROPDETECT_FRAMES` frames and count reported crop
/// rectangles: `(width, height, x, y)` -> number of stderr lines reporting it.
///
/// CONTRACT: empty map on spawn failure or `VIDEO_PROBE_TIMEOUT_SECS` timeout. Needs no source
/// dimensions, so it runs beside `probe_video_header` in `probe_the_geometry`'s scope.
/// UNIT: raw frame pixels parsed from cropdetect's `-v info` stderr.
pub(super) fn collect_video_crop_candidates(path: &PathBuf) -> HashMap<(u32, u32, u32, u32), u32> {
    let filter = video_cropdetect_filter();

    // Spawn then `engine_processes::adopt` before waiting (unlike `Command::output`): a crash
    // cannot leave the probe reading a file with nobody waiting for it.
    let child = match engine_processes::hidden_command(
        codecs::ffmpeg_program().unwrap_or_else(|| PathBuf::from("ffmpeg")),
    )
    .args([
        "-v",
        "info",
        "-err_detect",
        "ignore_err",
        "-fflags",
        "+genpts+discardcorrupt+igndts",
        "-i",
    ])
    .arg(path)
    .args([
        "-frames:v",
        VIDEO_CROPDETECT_FRAMES,
        "-vf",
        &filter,
        "-f",
        "null",
        "-",
    ])
    .stdout(Stdio::null())
    .stderr(Stdio::piped())
    .spawn()
    {
        Ok(child) => child,
        Err(_) => return HashMap::new(),
    };

    engine_processes::adopt(child.id());

    let output = match wait_bounded(child, Duration::from_secs(VIDEO_PROBE_TIMEOUT_SECS)) {
        Some(output) => output,
        None => return HashMap::new(),
    };

    let stderr = String::from_utf8_lossy(&output.stderr);
    let mut counts: HashMap<(u32, u32, u32, u32), u32> = HashMap::new();
    for line in stderr.lines() {
        if let Some(crop) = parse_cropdetect_line(line) {
            *counts
                .entry((crop.width, crop.height, crop.x, crop.y))
                .or_insert(0) += 1;
        }
    }

    counts
}

/// Highest-count candidate in `counts` that passes `validate_detected_crop`; ties go to the
/// larger `width * height` area, `None` if none is valid. Equal count and area resolve
/// arbitrarily (HashMap iteration order).
pub(super) fn best_valid_crop(
    counts: HashMap<(u32, u32, u32, u32), u32>,
    src_w: u32,
    src_h: u32,
) -> Option<VideoCrop> {
    let mut best: Option<(VideoCrop, u32)> = None;
    for ((width, height, x, y), count) in counts {
        let crop = VideoCrop {
            width,
            height,
            x,
            y,
        };
        if !validate_detected_crop(crop, src_w, src_h) {
            continue;
        }

        match best {
            Some((existing, existing_count)) => {
                let existing_area = (existing.width as u64) * (existing.height as u64);
                let candidate_area = (crop.width as u64) * (crop.height as u64);
                if count > existing_count
                    || (count == existing_count && candidate_area > existing_area)
                {
                    best = Some((crop, count));
                }
            }
            None => best = Some((crop, count)),
        }
    }

    best.map(|(crop, _)| crop)
}

/// Cached probe answer for `path`'s current `file_version` (mtime + len), or `None` if unprobed.
///
/// Cache-only lookup (cache mutex + one `file_version` metadata read, no external processes),
/// safe on the preview thread; `dimensions::video_probe_due` treats both `Measured` and
/// `Unmeasurable` as answered.
pub(super) fn cached_video_geometry(path: &Path) -> Option<ProbedGeometry> {
    let key = VideoGeometryKey {
        path: path.to_path_buf(),
        version: file_version(path),
    };

    video_geometry_cache().get(&key).cloned()
}

/// `frame_width * frame_height` of the measured film (whole raw frame, not crop), or `None` when
/// unprobed/`Unmeasurable`.
///
/// UNIT: pixels (`u64`). Cache-only read, borrowed without cloning. `video_hw::resolve_video_engine`
/// reads `None` as a film to hand over: prefers `Ffmpeg` where installed.
pub(super) fn cached_video_source_pixels(path: &Path) -> Option<u64> {
    let key = VideoGeometryKey {
        path: path.to_path_buf(),
        version: file_version(path),
    };

    match video_geometry_cache().get(&key) {
        Some(ProbedGeometry::Measured(geometry)) => {
            Some(u64::from(geometry.frame_width) * u64::from(geometry.frame_height))
        }
        _ => None,
    }
}

/// Clear all cached video geometry and `VIDEO_STREAM_FACTS`; the next hover probes again.
///
/// Engine-choice moves clear it at the next preview build
/// (`src/ui/preview_window/video_hw.rs::latch_engines_for_the_preview` -> `config::latch_engines`),
/// not when the tray row is written, so a preview on screen keeps its geometry. Non-engine rows
/// that change probe facts — the Subtitles toggle
/// (`src/shell/tray/commands/toggles.rs::toggle_video_subtitles`) — send
/// `PreviewMessage::ForgetVideoGeometry` on click.
///
/// `pub` (not `pub(super)`) so `src/ui/preview_window.rs` can `pub(crate) use` it; the module
/// itself is private.
pub fn forget_video_geometry() {
    video_geometry_cache().clear();
    if let Ok(mut facts) = VIDEO_STREAM_FACTS.lock() {
        facts.clear();
    }
}

/// Whether FFmpeg's geometry passes run: `!engine_alone && ffplay_installed`, where
/// `engine_alone = choice == VideoEngine::Native && (!fallback || engine_takes_the_film())`.
///
/// CONTRACT: non-`Native` choices (`Best`, `Hybrid`, `Ffmpeg`, `Mpv`) return `ffplay_installed`;
/// `probe_the_geometry` still routes an installed mpv to its header-only arm before the FFmpeg
/// passes. Explicit `Native` without fallback returns false without calling
/// `engine_takes_the_film`; `Native` with fallback on calls it once (which may open the file via
/// `named_for_the_media_engine` -> `video_player::plays`) and runs the passes only when the
/// engine declines the film, which is the one it hands on (see `probe_the_geometry`).
pub(super) fn probe_runs_ffmpeg(
    choice: VideoEngine,
    fallback: bool,
    ffplay_installed: bool,
    engine_takes_the_film: impl FnOnce() -> bool,
) -> bool {
    let engine_alone = choice == VideoEngine::Native && (!fallback || engine_takes_the_film());
    !engine_alone && ffplay_installed
}

/// Probe `path`'s geometry: cached answer if present, else `probe_the_geometry`.
///
/// Runs external processes on the FFmpeg arm, so callers must be off the preview thread:
/// `load.rs::load_video_thumbnail` (load worker) and `requests.rs::spawn_video_probe` (hover
/// probe thread). Answers are cached per path+version, `Unmeasurable` included, so a repeat
/// hover is a lookup.
///
/// Cold probes are traced to `pin_trace` (`probe cold ... asked` / `probe ... answered after
/// Nms`, file name only via `pin_trace::path_name`): one wait behind a box, a swap and a
/// caption's arrival.
pub(super) fn probe_video_geometry(path: &PathBuf) -> ProbedGeometry {
    let cold = cached_video_geometry(path).is_none();
    let asked_at = std::time::Instant::now();

    if cold {
        super::pin_trace::note_pin_trace!("probe cold {} asked", super::pin_trace::path_name(path));
    }

    let answer = probe_the_geometry(path);

    if cold {
        super::pin_trace::note_pin_trace!(
            "probe {} answered after {}ms",
            super::pin_trace::path_name(path),
            asked_at.elapsed().as_millis()
        );
    }

    answer
}

/// `probe_video_geometry`'s uncached body (its only caller): cache lookup, arm selection
/// (`native` / `mpv` / FFmpeg passes), geometry build and cache insert.
fn probe_the_geometry(path: &PathBuf) -> ProbedGeometry {
    let key = VideoGeometryKey {
        path: path.clone(),
        version: file_version(path),
    };

    if let Some(cached) = video_geometry_cache().get(&key) {
        return cached.clone();
    }

    // FFmpeg arm: `probe_video_header` + `collect_video_crop_candidates` run concurrently in
    // `std::thread::scope`, plus a sidecar `read_dir` leg when subtitles are wanted; the hover
    // waits for the slowest leg rather than each in turn.
    //
    // WHY concurrent: cropdetect decodes up to `VIDEO_CROPDETECT_FRAMES` frames and is the slow
    // leg; neither child needs the other's answer until the crop is validated. Subtitles share
    // the header pass (`probe_video_header`), so this is two child processes, not three.
    //
    // WHY sidecar walk here, not at launch: `video_launch::sidecar_for` is a `read_dir` of the
    // film's folder and used to run inside `start_video_playback` on the preview thread (which
    // every seek, resize, volume and track change re-enters). It is cached per file+version so a
    // relaunch never walks the folder again; it adds no spawn or deadline and runs behind the two
    // processes it would usually be faster than. Measured: the subtitle filter itself costs
    // ~40-120 ms even on a 4K file with 120 000 subtitle events, so cold-vs-warm hover latency
    // was the folder walk, not libass.
    //
    // `native` arm (`!probe_runs_ffmpeg`): explicit `Native` alone with the engine, or any choice
    // when FFmpeg's player is not installed (`ffplay_installed == false`). `engine_header` only:
    // no cropdetect, sidecar, subtitle resolve or gain scan, because the media engine renders
    // frames with no filter chain.
    //
    // `mpv` arm: mpv draws uncropped and handles its own subtitles (Subtitles on:
    // `--sub-auto=fuzzy` picks its own tracks and sidecars; off: `--sid=no --sub-auto=no`, see
    // `mpv_args`), so it wants a header and neither FFmpeg pass. Media stack
    // (`video_player::header`) gives shape and container duration without FFmpeg;
    // `probe_video_header` is only the fallback for a container the stack will not open, keeping
    // mpv independent of FFmpeg installs. Deliberately NO subtitle-stream probe on this arm:
    // FFprobe is the only reader of subtitle streams and spawning it per cold mpv hover would
    // slow the arm and re-couple it to an FFmpeg install, for a copied-subtitle pipeline mpv
    // never uses (the mpv launch arm returns before `subtitle_files::request_extraction` and
    // `derived` below is forced `None`; `mpv_args` draws embedded/sidecar tracks itself). The
    // mpv branches in `pin_playback::{add_the_subtitles_to_the_player,reload_pinned_subtitles,
    // reload_adopted_subtitles}` are defensive for a copy that exists from another state/route,
    // not fed by this arm.
    let native = {
        // Latched choice for the preview being built, not the live setting: same read
        // `video_hw::engine_choice` / `video_route` make
        // (`crate::config::config::video_engine_in_effect`). A probe under one engine and a
        // preview placed by another is a geometry neither wants.
        let (choice, fallback) = crate::config::config::video_engine_in_effect();
        !probe_runs_ffmpeg(choice, fallback, VideoEngine::Ffmpeg.installed(), || {
            named_for_the_media_engine(path)
        })
    };

    // Ask `video_route` for the mpv decision rather than restating the engine rule here (see
    // `video_hw::resolve_video_engine`): `Best` prefers mpv when installed; an explicit `Mpv` is
    // alone with fallback off and falls through to `Native`/`Ffmpeg` with it on; other choices'
    // fall-through never includes mpv.
    //
    // Safe here: no lock is held across this call (`video_route` takes `CONFIG` itself) and it
    // never re-enters this probe — it reads the geometry cache, installs and the media engine's
    // per-file answer (`video_player::plays`), asking neither FFprobe nor cropdetect.
    let mpv = video_route(path) == VideoRoute::Mpv;

    // Media-stack header (`src/readers/video_player/playback.rs::header`): frame size + aspect,
    // container duration, codec, fps. No subtitle/attachment stream lists (those are FFprobe's).
    let engine_header = || {
        // `header` gives raw frame + aspect; pre-apply `displayed_shape` here and force aspect to
        // `(1, 1)` so nothing later re-applies it. The media engine gets no filter chain (frames
        // are handed over as-is); only FFmpeg's player is told the ratio via
        // `video_playback::the_video_chain`.
        video_player::header(path).map(|header| {
            let (width, height) = video_player::displayed_shape(
                header.frame_width,
                header.frame_height,
                header.aspect,
            );
            VideoHeader {
                width,
                height,
                aspect: (1, 1),
                // Container-stated length (`presentation_duration`, `None` when unstated) rather
                // than nothing: the engine does not know its length until playing, but a pinned
                // film's bar is drawn against this (`pin_playback::pin_duration` ->
                // `PinTransport::duration`).
                duration: header.duration,
                subtitles: SubtitleStreams::default(),
                // No subtitle/attachment stream names from this read; empty lists keep
                // `subtitle_files::extraction_due` false ("no track to copy").
                subtitle_codecs: Vec::new(),
                attachment_codecs: Vec::new(),
                codec: header.codec.map(str::to_string),
                fps: header.fps,
            }
        })
    };

    let (header, candidates, sidecar) = if native {
        (engine_header(), Default::default(), None)
    } else if mpv {
        // Media stack first (needs nothing installed); `probe_video_header` only for a container
        // the stack will not open, else the file gets no box and no length. No FFprobe subtitle
        // pass on the common path: the empty lists are the deliberate mpv design (see the `mpv`
        // arm note above and `VideoHeader`'s GOTCHA); only the `probe_video_header` fallback can
        // fill them, and `derived` stays `None` either way.
        (
            video_player::header(path)
                .map(|header| VideoHeader {
                    width: header.frame_width,
                    height: header.frame_height,
                    // Raw frame + stated ratio: `probe_the_geometry` applies `displayed_shape`
                    // for the box (`VideoGeometry.width/height`); mpv renders with the file's
                    // own SAR.
                    aspect: header.aspect,
                    duration: header.duration,
                    subtitles: SubtitleStreams::default(),
                    subtitle_codecs: Vec::new(),
                    attachment_codecs: Vec::new(),
                    codec: header.codec.map(str::to_string),
                    fps: header.fps,
                })
                .or_else(|| probe_video_header(path)),
            Default::default(),
            None,
        )
    } else {
        std::thread::scope(|scope| {
            let header = scope.spawn(|| probe_video_header(path));
            let candidates = scope.spawn(|| collect_video_crop_candidates(path));
            // Sidecar leg only when subtitles are wanted: a folder `read_dir` paid whether or
            // not it finds a file; `video_launch::sidecar_for` re-checks the same gate.
            let sidecar = if subtitles_wanted() {
                Some(scope.spawn(|| video_launch::sidecar_for(path)))
            } else {
                None
            };

            (
                header.join().unwrap_or(None),
                candidates.join().unwrap_or_default(),
                sidecar.and_then(|sidecar| sidecar.join().unwrap_or(None)),
            )
        })
    };

    // Non-native fallback: if the FFprobe header failed (or on the mpv arm both earlier header
    // reads failed), try the media stack (`engine_header`) — shape/duration/codec/fps only, no
    // subtitle streams (FFprobe is the only reader of those). The native arm already took
    // `engine_header` above, so this `or_else` serves the non-native arms. GOTCHA: on the FFmpeg
    // arm cropdetect candidates can still be present when only the FFprobe header failed.
    let header = if native {
        header
    } else {
        header.or_else(engine_header)
    };

    let Some(header) = header else {
        // No header/picture at all. Probe the sound first: a video-named container holding a
        // playable audio stream and no picture is answered as audio from here on
        // (`audio_formats::remember_audio_only`; `src/formats/routing.rs` checks this verdict
        // before the video list, so the replayed hover lays out the audio card instead of a
        // shapeless video). Otherwise cache `Unmeasurable` as before.
        let playable = audio_track::ask(path, || probe_audio_track(path)).is_some();

        if playable {
            audio_formats::remember_audio_only(path);
        }

        let mut cache = video_geometry_cache();
        cache.insert(key, ProbedGeometry::Unmeasurable);

        return ProbedGeometry::Unmeasurable;
    };

    let VideoHeader {
        width: src_w,
        height: src_h,
        aspect: src_aspect,
        duration: src_duration,
        subtitles,
        subtitle_codecs,
        attachment_codecs,
        codec,
        fps,
    } = header;

    // Codec/fps for verbose caption facts (`pin_info::PinInfo::capture_verbose` via
    // `cached_video_stream_facts`); stored only when either is `Some` and before the geometry
    // insert, so a geometry lookup finds the facts that came with it.
    if codec.is_some() || fps.is_some() {
        if let Ok(mut facts) = VIDEO_STREAM_FACTS.lock() {
            facts.insert(
                key.clone(),
                VideoStreamFacts {
                    codec: codec.clone(),
                    fps,
                },
            );
        }
    }

    // Enforce the Subtitles switch here, not in the parsers: with the switch off the header pass
    // still prints `codec_type=subtitle` for every stream (that field is always requested), so
    // `parse_subtitle_streams`/`parse_stream_codecs` would still report streams. Zero all three
    // subtitle answers in the cached geometry; pin track rows, `extraction_due` and
    // `subtitle_filter` read them from there.
    let (subtitles, subtitle_codecs, attachment_codecs) = if subtitles_wanted() {
        (subtitles, subtitle_codecs, attachment_codecs)
    } else {
        (SubtitleStreams::default(), Vec::new(), Vec::new())
    };

    // Gain scan: `Normalize` for videos on (`normalizing_video` = `config.normalize_video_volume`
    // && `codecs::normalize_available()`), spawned on its own thread (`spawn_gain_scan`) so the
    // probe never waits on a full-file decode. A gain measurement decodes every sample: measured
    // 828 ms for a 20 s 2160p HEVC clip vs 238 ms cropdetect and 31 ms header, and a full episode
    // is orders of magnitude longer. `video_playback::start_video_playback_where` already asks
    // `audio_track::gain` at launch and starts the scan itself/plays unnormalized while unmeasured,
    // so moving it here loses nothing and keeps whole-file decode off the first-frame path.
    // `spawn_gain_scan` itself only checks an already-measured gain and the in-flight claim
    // (`MEASURING_GAIN`); the native arm skips the scan because the media engine applies no gain
    // filter. No direct test of the gate: the spawn sits behind FFmpeg probes and the only
    // observable is the gain after a full decode.
    if !native && normalizing_video() {
        spawn_gain_scan(path);
    }

    // `subtitle_files::resolve` only reads back what a finished extraction pass already left
    // (`sub<i>` files); it never spawns the pass. The pass is a whole-film read and is asked at
    // launch (`subtitle_files::request_extraction` from
    // `video_playback::start_video_playback_where`) so a hover the pointer merely passes over
    // never pays it. The geometry carries `derived`, `sidecar` and the codec lists so the launch
    // needs one lookup.
    let derived = if native || mpv || !subtitles_wanted() {
        // Native/mpv or Subtitles off: no folder read for copied tracks. Native draws no
        // subtitles; mpv handles its own tracks/sidecars (`mpv_args`: `--sub-auto=fuzzy` when
        // on, `--sid=no --sub-auto=no` when off), its launch arm returns before
        // `request_extraction`, and its geometry carries no subtitle facts on the common
        // `video_player::header` path (see the `mpv` arm note above), so `extraction_due` /
        // `video_copy_ready` / `add_the_subtitles_to_the_player` / `reload_adopted_subtitles`
        // are never fed by an mpv probe. `subtitle_files::resolve` re-checks `subtitles_wanted`.
        None
    } else {
        subtitle_files::resolve(path, &subtitle_codecs)
    };

    let crop = best_valid_crop(candidates, src_w, src_h);

    // `frame_width/frame_height` hold the raw frame while `width/height` hold the displayed
    // shape (crop or full frame, `displayed_shape` with `aspect`): FFmpeg's player takes the
    // crop in raw-frame pixels and squares via `video_playback::the_video_chain`, while the media
    // engine gets the crop as a normalized share of the raw frame (`video_player::Crop`).
    //
    // `sidecar`/`derived` are cached here so the launch reads them off the geometry it already
    // holds (`video_playback::start_video_playback_where`; `dimensions::video_sidecar` is a
    // `#[cfg(test)]` accessor) and never walks the folder on the preview thread. `derived` is
    // read from disk now (`subtitle_files::resolve`), not awaited from a running extraction.
    let geometry = if let Some(crop) = crop {
        let (width, height) = video_player::displayed_shape(crop.width, crop.height, src_aspect);
        VideoGeometry {
            width,
            height,
            frame_width: src_w,
            frame_height: src_h,
            crop: Some(crop),
            duration: src_duration,
            subtitles,
            sidecar,
            derived,
            // Extraction command's codec inputs, cached so `request_extraction` needs no second
            // header read (see `VideoHeader::subtitle_codecs`).
            subtitle_codecs,
            attachment_codecs,
            // Fresh geometry entry: no extraction has failed yet. A failure is written into
            // this cache entry by `subtitle_files::finish`; later probes hit the cache lookup at
            // the top and do not re-probe.
            subtitle_extraction_failed: false,
        }
    } else {
        let (width, height) = video_player::displayed_shape(src_w, src_h, src_aspect);
        VideoGeometry {
            width,
            height,
            frame_width: src_w,
            frame_height: src_h,
            crop: None,
            duration: src_duration,
            subtitles,
            sidecar,
            derived,
            subtitle_codecs,
            attachment_codecs,
            subtitle_extraction_failed: false,
        }
    };

    let mut cache = video_geometry_cache();
    // Cloned because `VideoGeometry` is not `Copy` (holds `Vec`s/`PathBuf`s): one clone per cold
    // probe keeps a copy in the cache and hands one to the caller.
    cache.insert(key, ProbedGeometry::Measured(geometry.clone()));

    ProbedGeometry::Measured(geometry)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_stream_facts_are_the_first_picture_stream_s_codec_and_pace() {
        let report = "\
index=0
codec_name=subrip
codec_type=subtitle
index=1
codec_name=h264
codec_type=video
width=1920
height=1080
r_frame_rate=24000/1001
avg_frame_rate=24000/1001
index=2
codec_name=aac
codec_type=audio
index=3
codec_name=hevc
codec_type=video
width=1280
height=720
r_frame_rate=50/1
avg_frame_rate=50/1
index=4
codec_name=mov_text
codec_type=subtitle
duration=6127.0
";
        let (codec, fps) = parse_video_stream_facts(report);
        assert_eq!(codec.as_deref(), Some("H.264"));
        assert!((fps.unwrap() - 23.976024).abs() < 0.0001);
    }

    #[test]
    fn a_pace_comes_from_the_average_first_and_the_nominal_rate_where_there_is_none() {
        assert_eq!(
            parse_frame_rate("24000/1001").map(|rate| rate.round()),
            Some(24.0)
        );
        assert_eq!(parse_frame_rate("30"), Some(30.0));
        assert_eq!(parse_frame_rate("0/0"), None);
        assert_eq!(parse_frame_rate("N/A"), None);
        assert_eq!(parse_frame_rate("0"), None);

        let report = "\
codec_name=vp9
codec_type=video
r_frame_rate=90000/3001
avg_frame_rate=0/0
";
        let (codec, fps) = parse_video_stream_facts(report);
        assert_eq!(codec.as_deref(), Some("VP9"));
        assert!((fps.unwrap() - 29.99).abs() < 0.01);
    }

    #[test]
    fn a_file_with_no_picture_stream_answers_no_codec_and_no_pace() {
        let report = "\
codec_name=aac
codec_type=audio
sample_rate=44100
duration=120.0
";
        assert_eq!(parse_video_stream_facts(report), (None, None));
    }

    #[test]
    fn a_video_codec_is_named_the_way_a_person_reads_it_and_in_capitals_otherwise() {
        assert_eq!(video_codec_label("h264"), "H.264");
        assert_eq!(video_codec_label("hevc"), "H.265");
        assert_eq!(video_codec_label("av1"), "AV1");
        assert_eq!(video_codec_label("mpeg4"), "MPEG-4");
        assert_eq!(video_codec_label("weird_codec"), "WEIRD_CODEC");
    }
}
