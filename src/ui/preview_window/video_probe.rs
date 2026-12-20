//! What a film is asked of FFprobe: its size and length, the subtitle streams it holds, and
//! the crop the picture is really drawn in.
//!
//! The first three of those are one pass over one header rather than a pass each, which is what
//! `probe_video_header` is for; the crop is a pass of its own because it decodes frames, and is
//! the leg a hover waits for.

use super::*;

pub(super) const VIDEO_CROPDETECT_LIMIT: &str = "24";
// 8, not 16: 480/720/1080/1440/2160 are all multiples of 8, so a whole frame floors to itself
// and the full-frame refusal below catches it. Round 16 floored 1080 to 1072 and was accepted.
pub(super) const VIDEO_CROPDETECT_ROUND: &str = "8";
pub(super) const VIDEO_CROPDETECT_FRAMES: &str = "48";
pub(super) const VIDEO_CROP_MAX_AXIS_TRIM_RATIO: f32 = 0.10;
pub(super) const VIDEO_CROP_MAX_ASYMMETRY_PX: i32 = 12;
// Under one detector grid step off both axes is codec padding (H.264 pads 1080 to 1088) or
// rounding, not a letterbox.
pub(super) const VIDEO_CROP_MIN_AXIS_TRIM_PX: u32 = 16;

/// How long either of a video's two probes is given before it is killed and the file is
/// answered as one that could not be measured.
///
/// The wait this bounds is the one wait in the preview that nothing else ends: the hover is
/// in a `PendingLoad` that is not waiting on an engine, so the cap a page is waited for under
/// is not standing behind it, and a file no probe ever answers for is a spinner that stands
/// at the pointer until the pointer moves. Ten seconds is what a player's own start is given
/// (`VIDEO_START_WAIT_SECS`) and the same order as the work — forty-eight decoded frames of a
/// 4K file is the slow case — and what a file slower than this is answered with is a video
/// placed without its crop, which is what a file `ffprobe` could not read has always been
/// given. If a file of the user's turns out to be slower than this, it is one constant.
pub(super) const VIDEO_PROBE_TIMEOUT_SECS: u64 = 10;

/// Wait for one of a probe's children, giving up after `timeout`, and answer with what it
/// wrote or with nothing at all.
///
/// A child that is still running at the deadline is killed *before* anything is read of it,
/// because what is being stopped is not the answer but the work: a cropdetect pass over a
/// file whose frames it cannot keep up with runs until the file ends, and a hover that has
/// given up on it is a hover that must not leave it running. The wait that follows the kill
/// is what reaps it, and the output a killed child leaves behind is a partial line — which
/// is the answer arm both callers already have for a probe that answered nothing.
///
/// A child that has finished needs no kill and no second wait: `wait_with_output` drains the
/// pipes and is what closes them, and the handle being signalled is what says there is
/// something to drain. Nothing here is recorded to strike off — the probes are adopted and
/// never written down, a process of a few dozen milliseconds having no file to leave.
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

/// What one read of a file's header answers: the shape of its first picture, how long it plays,
/// and what subtitle streams it holds.
///
/// The three are one read rather than three because they are all in the same header, and a read
/// of a header is paid for twice over once it has a process of its own: a spawn to begin with,
/// the file opened and its streams walked again, and a deadline of its own standing on the hover
/// that waits for it. **Measured on this machine, two `ffprobe` passes run beside each other cost
/// 34–61 ms against 31–51 ms for one pass carrying all three answers** — and the reason the two
/// were ever apart was not one that survives being written down: each was asking for every
/// stream, so neither could be narrowed, and two passes over one header is two walks of it.
///
/// So one `ffprobe`, no stream selection, asking for every field any of the three wants.
pub(super) struct VideoHeader {
    /// The **frame** size, in the file's own pixels: not the shape it is displayed at, which is
    /// `displayed_shape`'s business (see `aspect`).
    pub(super) width: u32,
    pub(super) height: u32,
    /// The shape of one pixel as the file states it, which is what makes a 1080 x 1080 frame a
    /// 9:16 picture. `(1, 1)` where the file says nothing usable, which is the square pixel.
    pub(super) aspect: (u32, u32),
    pub(super) duration: Option<f64>,
    pub(super) subtitles: SubtitleStreams,
    /// The codec name of every subtitle stream, by subtitle-relative index, which is what the
    /// extraction command is built from: one output per codec that has a small form, at the
    /// index `-map 0:s:<i>` masks (see `subtitle_files::extraction_args`).
    pub(super) subtitle_codecs: Vec<String>,
    /// The codec name of every attachment stream, in the order the container holds them, which
    /// is the order the extraction's dump specifier counts in — the container's fonts are only
    /// dumped, and a cover image is not, so the index has to be the container's own rather than
    /// one this app renumbered.
    pub(super) attachment_codecs: Vec<String>,
    /// The codec the first picture stream is in, where ffprobe named one — the name every caption's
    /// verbose facts say, read out of the same pass that answered the shape
    /// (`parse_video_stream_facts`).
    pub(super) codec: Option<String>,
    /// Frames a second the first picture stream plays at, where ffprobe stated a pace for it.
    pub(super) fps: Option<f64>,
}

/// Whether a film's subtitle tracks are wanted at all, which is the `Preview Settings → Video
/// → Subtitles` setting's own answer: off where the app starts, so a probe
/// names no subtitle stream, a launch copies none out and a player draws none.
pub(super) fn subtitles_wanted() -> bool {
    CONFIG
        .lock()
        .map(|config| config.video_subtitles)
        .unwrap_or(DEFAULT_VIDEO_SUBTITLES)
}

/// Read all three of a file's header answers with one pass over it: the shape of its first
/// picture, its length, and its subtitle streams.
pub(super) fn probe_video_header(path: &PathBuf) -> Option<VideoHeader> {
    // Spawned rather than run through `Command::output`, which is these two calls
    // under one name, so that the probe is in the job before it is waited on: a
    // probe left behind by a crash would otherwise go on reading a file that nobody
    // is waiting for. The wait that follows is bounded rather than the plain one, so
    // that a file this probe cannot finish with is answered rather than waited on
    // (see `wait_bounded`).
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
            // No `-select_streams`, because the streams wanted are two kinds of stream and a
            // selection names one of them: `v:0` is the picture on its own and `s` would be the
            // subtitles on their own, so the one selection that could carry both does not exist.
            // Asking for the whole header and reading the two kinds out of it is what makes this
            // one pass rather than two (see `VideoHeader`).
            //
            // `width` and `height` are asked of every stream rather than only of a picture, which
            // is what puts a `width=N/A` in the output for every subtitle stream — see
            // `parse_video_picture`, where that line is the reason the picture is read off the
            // first video stream rather than off whichever line came last. `codec_name` rides
            // along for the same shape of reason: it is the one field the extraction needs and
            // the header already holds, so asking for it here saves the second read of the file
            // the extraction's command would otherwise be built from (see `parse_stream_codecs`).
            //
            // `sample_aspect_ratio` is asked of every stream too, and prints `N/A` for a stream
            // that is not a picture — the ratio is the other half of the shape the header answers
            // (see `parse_pixel_aspect` and `displayed_shape`).
            //
            // Both of those, and `stream_disposition=default` (which is what marks the player's
            // own first choice, see `parse_subtitle_streams`), exist in the list for the
            // subtitle answers alone — so where the `Subtitles` switch is off they are
            // asked for not at all, and the header pass never names a subtitle stream. The
            // parsers tolerate their absence: they key off lines that are simply not printed
            // (see `probe_video_geometry`, which zeroes the answers anyway, because
            // `codec_type=subtitle` is still asked of every stream and so still prints).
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
        // The frame pair above and the ratio here are the two halves of the displayed shape,
        // and the ratio is read off the same first video stream rather than of any stream.
        aspect: parse_pixel_aspect(&output_str).unwrap_or((1, 1)),
        duration,
        subtitles: parse_subtitle_streams(&output_str),
        subtitle_codecs,
        attachment_codecs,
        codec,
        fps,
    })
}

/// The **frame** of the first picture a probe's flat answer describes, and how long the file is.
///
/// The shape answered here is the frame's own, in the file's pixels — the shape it is *displayed*
/// at is that frame corrected by the file's pixel aspect, which `parse_pixel_aspect` reads beside
/// this and `displayed_shape` applies (see `probe_video_geometry`).
///
/// **Only the first video stream is read, and that is the whole of what this half of the parser
/// is for.** Asking for the whole header means every stream prints its own `width` and `height`,
/// and a stream that is not a picture prints `N/A` for both — so a parser that took the last pair
/// it saw, which is all the shape needed when `-select_streams v:0` meant no other stream ever
/// printed one, reads a subtitled file as a container with no picture in it and answers it
/// `Unmeasurable` (see `probe_video_geometry`). Keying off `codec_type` and taking the first
/// video stream instead is what makes the two answers the same answer.
///
/// The length is the format's own rather than a stream's, because a stream with no length of its
/// own — a live capture, a container that does not say — answers `N/A`, which is the same answer
/// as nothing at all here.
pub(super) fn parse_video_picture(probe: &str) -> Option<(u32, u32, Option<f64>)> {
    let mut picture = None;
    let mut duration = None;

    // Whether the stream being read is the picture, and whether one has been taken already — the two
    // kept apart because a file may hold more than one video stream and only the first is its
    // shape. A stream that is not a picture is read for neither, which is what keeps a subtitle
    // stream's `N/A` pair out of the answer.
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
            // A stream begins here, so what the one before it said is finished with — and only a
            // video stream is one whose numbers were taken, so a subtitle stream's `N/A` pair can
            // neither become the shape nor erase one.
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

/// The shape of one pixel as the first video stream of a probe's flat answer states it, or
/// `None` where the file says nothing usable about it.
///
/// `sample_aspect_ratio` is printed for every stream, so it is read the same way the frame pair
/// is — off the first video stream alone — and a stream that is not a picture prints `N/A`, which
/// parses to nothing here rather than to a ratio. A file that states `0:1` is stated as nothing
/// too: a pixel of no width is not a shape. `(1, 1)` — the square pixel — is the caller's default,
/// because a ratio the file never stated is a file that shows its frame as it holds it.
pub(super) fn parse_pixel_aspect(probe: &str) -> Option<(u32, u32)> {
    let mut aspect = None;
    let mut wants_picture = false;
    let mut seen_video = false;

    for line in probe.lines() {
        let Some((key, value)) = line.trim().split_once('=') else {
            continue;
        };

        match key.trim() {
            // The same first-video-stream rule the frame pair is read with: a subtitle stream
            // printing `N/A` here is not an answer about the picture.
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

/// The subtitle streams of a probe's flat answer: how many there are and which the player would
/// pick by itself.
///
/// The player's own choice is the first stream the container marks as the default one, and the
/// first subtitle stream at all where the container marks none — which is how FFmpeg resolves
/// it, and reproducing the rule here is the whole of what makes an unchosen track survive a
/// relaunch unchanged rather than becoming whatever this app happened to guess was first.
///
/// The count is taken before the default is settled rather than by counting the parsed list
/// afterwards, so that a container which marks no default still has its first subtitle stream as
/// `first` rather than as a stream that was never looked for.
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
                // A stream begins here, so the disposition read for the previous one is finished
                // with. Keying off the codec type rather than off the index is what keeps the two
                // in step for a container that has chosen not to number its streams.
                last_is_subtitle = value.trim() == "subtitle";
                if last_is_subtitle {
                    count += 1;
                }
            }
            // The disposition belongs to the stream just above it, so it is only allowed to name
            // a default while that stream is a subtitle one — otherwise the default *video*
            // stream would be taken for a default subtitle track, which is the mistake a file
            // with no subtitles at all would otherwise produce.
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

/// The codec name of every subtitle stream and every attachment in a probe's flat answer.
///
/// The subtitle names are held by subtitle-relative index, because that is the index every other
/// subtitle question here counts in — `-sst s:<i>`, the filter's `si=`, and the extraction's
/// `-map 0:s:<i>` — while the attachment names are held in the container's own stream order,
/// because that is what the extraction's `-dump_attachment:t:<n>` specifier counts in. Both are
/// read out of the same pass that answered the shape and the streams, rather than out of a
/// second look at the file: what each of them is for is building one command, and the command
/// is built once per film (see `subtitle_files::extraction_args`).
///
/// The name belongs to the stream *above* it in FFprobe's flat output — `codec_name` is printed
/// before `codec_type` — so it is held until the type line says which list it goes into, the
/// same shape the disposition above is read with. A stream of any other kind is not a name
/// either list wants.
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

/// The codec and pace of a probe's flat answer's **first picture stream**: the codec's own name
/// (`H.264`, `H.265`, `VP9`, `AV1` and the rest of `video_codec_label`'s table) and the frames a
/// second it plays at, where the stream states one.
///
/// It is read off the same first-video-stream rule the shape is: `codec_name` is printed ahead of
/// the `codec_type` line that says which stream it belongs to, and the two pace lines after it —
/// `avg_frame_rate` first as the average a person means by "fps", `r_frame_rate` where the file
/// states no average. A stream printing `0/0` states nothing, which is no pace rather than a zero.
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

/// A frame rate as FFprobe writes one — `24000/1001` — turned into the pace it names, or `None`
/// for a ratio that names none (`0/0` and `N/A` are both that).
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

/// What a video codec is called, by the name FFmpeg writes it under: the words a person reads on a
/// caption, and the name in capitals where the table has no friendly spelling for it.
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

/// The detector's filter string, which is what the round it floors to is asked of.
pub(super) fn video_cropdetect_filter() -> String {
    format!(
        "cropdetect={}:{}:0",
        VIDEO_CROPDETECT_LIMIT, VIDEO_CROPDETECT_ROUND
    )
}

/// Every crop rectangle ffmpeg's detector reported for the file, with the number
/// of frames that reported it. The source dimensions are not needed to collect
/// them, which is what lets this run alongside the probe that reads them.
pub(super) fn collect_video_crop_candidates(path: &PathBuf) -> HashMap<(u32, u32, u32, u32), u32> {
    let filter = video_cropdetect_filter();

    // Spawned rather than run through `Command::output` for the same reason the
    // ffprobe next to it is: a probe that is in the job is one a crash cannot leave
    // reading a file with nobody waiting for it.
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

/// The crop the detector was most sure of, among those that hold up against the
/// source dimensions.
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

/// The geometry a video has already been probed for, when it has been probed at all: the
/// answer the probe gave, read from the cache and nothing else.
///
/// This is the lookup the preview thread is allowed to make — it is a mutex and a hash,
/// not two external processes — and it is what tells a hover whether its file has been
/// measured yet (see `video_probe_due`).
pub(super) fn cached_video_geometry(path: &Path) -> Option<ProbedGeometry> {
    let key = VideoGeometryKey {
        path: path.to_path_buf(),
        version: file_version(path),
    };

    video_geometry_cache().get(&key).cloned()
}

/// The total pixels of the film `path`, where the probe has measured it: the whole frame the file
/// holds rather than the crop the picture is drawn in, because what the hybrid weighs is what there
/// is to decode. It is read without cloning the geometry, since all the route wants is the one
/// number, and `None` where the file has not been measured — which the hybrid reads as a film to
/// hand over where FFmpeg's player is installed (see `video_hw::resolve_video_engine`).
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

/// Give up every probed geometry: the engine choice moved, and a geometry read by FFprobe is not
/// the geometry a media-engine preview wants (or the reverse), so the next hover probes again.
///
/// It is given up where the choice is *read* rather than where it is written in the tray: a row
/// moved while a preview is up is not one that reaches it, so the geometry that preview is being
/// placed by has to stand until the next one begins (see `latch_engines_for_the_preview`). The
/// rows that reach it for settings that are not an engine — a film's subtitles — still give it
/// up on the click.
///
/// It is `pub` because the tray reaches it through the re-export `preview_window` makes, and a
/// re-export cannot be wider than what it names.
pub fn forget_video_geometry() {
    video_geometry_cache().clear();
    if let Ok(mut facts) = VIDEO_STREAM_FACTS.lock() {
        facts.clear();
    }
}

/// Whether the geometry probe runs FFmpeg's passes for a film.
///
/// It does for every choice that may reach FFmpeg's player — `Best` and `Hybrid`, which hand a big
/// film over, and an explicit `Ffmpeg` — and not for an explicit `Native` with nothing to hand the
/// film on: the engine alone answers there, and FFmpeg's passes would be work for a player nobody
/// hands it to. An explicit `Native` with the fallback on is the engine alone too *where the engine
/// will take the film*; a film it will not take is handed on, so the passes run and the player that
/// gets it is given a geometry rather than a bare window (see `VideoEngine` and
/// `probe_video_geometry`).
///
/// `engine_takes_the_film` is asked only where the answer matters, which is what keeps the file
/// from being opened for a choice that does not consult it.
pub(super) fn probe_runs_ffmpeg(
    choice: VideoEngine,
    fallback: bool,
    ffplay_installed: bool,
    engine_takes_the_film: impl FnOnce() -> bool,
) -> bool {
    let engine_alone = choice == VideoEngine::Native && (!fallback || engine_takes_the_film());
    !engine_alone && ffplay_installed
}

/// Probe a video's geometry, from the cache when the file and its version have been
/// probed before.
///
/// This is the one caller that may run the two external processes, so it is only ever
/// called from a thread whose waiting does not matter: the load worker, and the probe a
/// hover is waiting on (see `video_probe_due` in the preview loop). What it answers is
/// held — the failure included — so the next hover of the file is a lookup.
/// **A file read from cold is the one wait a pin's first seconds are made of**, and the trace says
/// whether what was slow was this or the window: a probe that was already answered is the arithmetic
/// below, and a cold one is two external processes for FFmpeg's arm or a header read for mpv's — the
/// answer a box, a swap and a caption's arrival are all held for (see `pin_trace`).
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

/// The probe itself: the cache first, and the passes where the file has not been measured (see
/// `probe_video_geometry`, which is the only caller and the one that writes the wait down).
fn probe_the_geometry(path: &PathBuf) -> ProbedGeometry {
    let key = VideoGeometryKey {
        path: path.clone(),
        version: file_version(path),
    };

    if let Some(cached) = video_geometry_cache().get(&key) {
        return cached.clone();
    }

    // Two external processes, and the detector is the one that decodes frames: neither needs
    // the other's answer until the crop is validated, so they run at once and the hover waits
    // for the slower one rather than for both in turn.
    //
    // **A file's subtitle streams used to be a third of them**, run beside these two on the
    // reasoning that a header read does not wait on a decode — which was true, and left a hover
    // paying a third spawn and a third deadline for a read that shares a header with the shape
    // and the length anyway. It is the same pass now (see `probe_video_header`), so the count is
    // still in hand before the hover's player is launched and the hover waits for two processes
    // rather than three.
    //
    // **A read of the film's own folder is a third leg, and it is here rather than at the launch
    // for the same reason the gain scan above was moved off the other thread.** Finding the
    // sidecar beside a film is a `read_dir` of that folder (see `video_launch::sidecar_for`), and
    // it was being walked from inside `start_video_playback` — which is the preview thread, the one
    // thread that must not wait, and which every seek, resize, volume change and track change goes
    // back through. It was also the only cold-sensitive piece of the whole path: the subtitle
    // filter itself costs ~40-120ms even on a 4K file carrying 120 000 subtitle events, so a hover
    // is slow cold and fast warm because of the walk and not because of libass.
    //
    // A third leg is nearly free here, which is the whole of what moving it buys. It is a
    // `read_dir` rather than a process, so it costs no spawn and adds no deadline, and the hover
    // waits for the slowest of the three legs rather than for all of them in turn — so the walk is
    // now behind the two processes it was very likely to be slower than anyway. And it is asked
    // once per file and version rather than once per launch, so a resize no longer pays it again.
    // A native choice asks the engine alone where the engine will take the film and nothing will
    // hand it on: the shape is the engine's own, and there is no crop to detect, no subtitle stream
    // to copy, no sidecar to find and no gain to measure for a player that renders frames and
    // nothing else. Every other case may reach FFmpeg's player, and it is this probe that reads the
    // size the hybrid decides on — so FFmpeg's passes run for it, exactly as the default did before
    // the engine was a setting (see `VideoEngine::Hybrid`). An explicit native choice with the
    // fallback on runs them for a film the engine will not take, which is the one it hands on, so
    // the player that gets it is given a geometry rather than a bare window.
    //
    // **mpv is the case between the two: it wants a header and neither of FFmpeg's passes.**
    // mpv draws the picture uncropped and finds its own sidecars, so `collect_video_crop_candidates`
    // decodes frames and `sidecar_for` walks the folder for answers mpv never reads — while the
    // shape the box is placed at and the length the loop and the pin read are one read of the file's
    // own header. **That read is the media stack's rather than FFprobe's**, which is the whole of
    // what keeps mpv independent of FFmpeg: a container's shape is in a source reader's media type
    // and its length in the media source's presentation attribute, so a machine with no FFmpeg on it
    // at all can still answer both (see `video_player::header`). FFprobe's pass is the
    // fall-through for a container the stack will not open, not the road.
    let native = {
        // The choice the preview being probed for was built under rather than the setting of
        // now, which is the same read `video_route` makes: a probe run under one engine and a
        // preview placed by another is a geometry neither of them wants (see
        // `video_engine_in_effect`).
        let (choice, fallback) = crate::config::config::video_engine_in_effect();
        !probe_runs_ffmpeg(choice, fallback, VideoEngine::Ffmpeg.installed(), || {
            named_for_the_media_engine(path)
        })
    };

    // The mpv route is asked of the rule that owns it rather than restated here. Its install is
    // not the whole of the answer — `Best` reaches mpv, an explicit `Mpv` is the engine alone, and
    // the fall-through of every other choice deliberately does not reach it — so a second
    // statement of the rule here would be a copy that drifts (see `resolve_video_engine`).
    //
    // It is safe to ask from here: `video_route` locks the configuration itself and no lock of
    // this one is held across the call above, and it never comes back through this probe — it
    // reads the geometry cache, the install and the media engine's own per-file answer, and asks
    // neither FFprobe nor the detector (see `video_route`).
    let mpv = video_route(path) == VideoRoute::Mpv;

    // What the media engine's own read of the file answers with: the shape, and the length the
    // container states (see `video_player::header`). No subtitle streams, because the read that
    // names them is FFprobe's and this one never asks (see `video_player`).
    let engine_header = || {
        // `header` answers the frame's own size and the ratio beside it, so the displayed shape is
        // made here — nothing below may re-apply a ratio. An engine frame is delivered without a
        // filter chain in front of it (see `probe_video_geometry`'s crop note), so the proportion is
        // the engine's own and has already been taken; only FFmpeg's player, which is handed the raw
        // frame, is told about a pixel aspect (see the `vf` chain in `start_video_playback_where`).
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
                // **The length the container states rather than nothing.** The engine does not know
                // one until the file is playing, but the *container* does, and that is what a pinned
                // film's bar is drawn against (see `pin_duration`).
                duration: header.duration,
                subtitles: SubtitleStreams::default(),
                // Nothing read the streams, so nothing knows a codec name — which is the same
                // answer the extraction takes as "no track to copy" (see `extraction_due`).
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
        // The media stack's own read first, because it is this app's and needs nothing installed;
        // FFprobe's pass only where the container is one the stack will not open, which is the file
        // that would otherwise be placed with no box and given no length at all.
        (
            video_player::header(path)
                .map(|header| VideoHeader {
                    width: header.frame_width,
                    height: header.frame_height,
                    // The ratio is stated rather than applied, because FFmpeg's player is the one
                    // told about a pixel aspect while mpv applies the file's own (see `mpv_args`).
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
            // The sidecar leg runs only where subtitles are wanted: it is a walk of
            // the film's folder for a file nothing would ever draw beside the film
            // otherwise, and the walk is paid whether it answers or not (see
            // `video_launch::sidecar_for`, which holds the gate itself too).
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

    // A file FFmpeg is not there for — or one its own probe could not read — is asked of
    // the media engine Windows has, which is also the engine that would play it. That is
    // the whole of the fallback's geometry: there is no crop to detect, because cropdetect
    // is an FFmpeg filter and the engine is handed the frame as the file holds it. It is
    // also the whole of what is known of such a file's subtitles, which is nothing: the
    // engine answers with a shape, and the read that would have said what else the file
    // holds is the one that could not read it (see `video_subtitles`). A native route has
    // already taken this answer above, so the fallback is the FFmpeg arm's alone.
    let header = if native {
        header
    } else {
        header.or_else(engine_header)
    };

    let Some(header) = header else {
        // No picture in the file at all — which leaves two answers, and the one that matters
        // is asked first. A container of a video's name whose streams hold a sound and no
        // picture is a song: the sound is probed for, and a machine that can play it is
        // answered as one from here on, because the router asks this verdict before it asks
        // the video list — so the hover that is replayed for this probe is laid out as the
        // card it is rather than dropped as a video with no shape (see
        // `audio_formats::probed_audio_only`). What is left is a file nothing here can read,
        // which is the answer this arm always gave it.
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

    // The codec and pace are kept beside the geometry, for the facts a caption's verbose mode
    // says: written before the geometry is inserted, so a lookup that finds the geometry finds
    // the pair that came with it.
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

    // The gate is answered here rather than left to the parsers: the header pass names
    // no subtitle stream where the switch is off (see `probe_video_header`), but it
    // still prints a `codec_type=subtitle` line for every subtitle stream the file
    // holds, so the parsers would still count a stream nothing may draw. The three
    // answers are zeroed whatever the header said, which is what turns every
    // subtitle path off for this file — the pin's track rows, `extraction_due` and
    // the filter all read them out of the geometry entry below.
    let (subtitles, subtitle_codecs, attachment_codecs) = if subtitles_wanted() {
        (subtitles, subtitle_codecs, attachment_codecs)
    } else {
        (SubtitleStreams::default(), Vec::new(), Vec::new())
    };

    // The film's soundtrack is measured beside its geometry where `Normalize` is on for videos —
    // but on a thread of its own, and that is the whole of the change.
    //
    // **A gain measurement decodes every sample of the file, so its cost is the length of the
    // film rather than anything about the film.** Measured: 828ms for a twenty-second 2160p HEVC
    // clip, against 238ms for the cropdetect pass beside it and 31ms for the header read — and the
    // clip is the short case, because the decoder is what is being waited on and a full-length
    // episode is two orders of magnitude longer than that. It was being waited on *here*, on the
    // thread the hover is waiting on, so a user who had turned `Normalize` on for videos paid a
    // decode of the whole film before the first frame of it was asked for.
    //
    // Nothing is lost by moving it. `start_video_playback` already asks for the gain, and where
    // nothing has measured it yet it starts the scan itself and plays the film as the file holds
    // it — so this was a second measurement of the same thing, on the one thread that must not be
    // waiting, for a gain the very next launch already knows how to do without.
    //
    // At the setting's own start (`Normalize` is off for videos) this is nothing at all, and it
    // stays nothing at every setting — which is what "no full-file decode on the way to a first
    // frame" has to mean to be worth anything. The gate is the setting's own — the one the
    // launch reads too (see `normalizing_video` and `start_video_playback`) — and not ffmpeg's
    // presence, which is all `spawn_gain_scan` asks of its own: a machine that could measure
    // but a user who has not asked it to is a machine that measures nothing here. Nothing
    // tests the gate: the spawn sits behind probes that need FFmpeg, and the one observable
    // that tells a spawned scan from an unspawed one is the gain it leaves behind — readable
    // only once the whole-file decode the scan is has run, which is a wall-clock assertion
    // rather than a seam.
    // A native route measures nothing, and the reason is the launch rather than this thread: the
    // gain is applied by FFmpeg's player's own filter, and a media-engine video is drawn from the
    // engine's frames with nothing in front of them. Asking FFmpeg to decode the whole film for a
    // gain nothing will use is the same leak the two probes above were spared here.
    if !native && normalizing_video() {
        spawn_gain_scan(path);
    }

    // **What is already copied out of the film is read here, once, and the copy of what is not
    // there yet is asked for by the launch rather than by this probe.** The pass that makes one
    // is a whole read of the film (see `subtitle_files`), and asking for it here would ask for
    // it on behalf of a hover the pointer may only be passing over — so the ask is placed where
    // a film is actually put on screen (see `subtitle_files::request_extraction`), and what a
    // *dropped* copy costs is the read of a film nobody is watching.
    //
    // What this probe leaves for that launch is the answer itself: the small files a pass before
    // it left, the sidecar beside the film, and the codec names the pass's own command is built
    // from, all held together in the geometry entry below.
    let derived = if native || mpv || !subtitles_wanted() {
        // A player that shows no subtitles has nothing to draw from a copied track, so the folder
        // is not read for one either (see `subtitle_files` and `video_player`); the switch off is
        // that same answer for the whole of the file, and `resolve` holds it too.
        //
        // **mpv is the second player that reads nothing this app writes**: it draws the film's
        // own tracks and the sidecars beside it by itself, so a copy of a track is a file nothing
        // will open — and the launch does not ask for one on that route either (see
        // `start_video_playback`, which is where the ask is placed).
        None
    } else {
        subtitle_files::resolve(path, &subtitle_codecs)
    };

    let crop = best_valid_crop(candidates, src_w, src_h);

    // The frame is kept beside the crop rather than only in the shape, because the two players
    // are told about a crop in different terms: FFmpeg's player in pixels, and the media engine
    // as a share of the frame the rectangle was cut from (see `video_player::Crop`).
    //
    // **The crop stays in the file's own pixels while the shape is the one it is displayed at**,
    // which is the split `frame_width/frame_height` beside `width/height` carries: FFmpeg's player
    // is told the rectangle in the frame's pixels and squares the pixels itself afterwards (see the
    // `vf` chain in `start_video_playback_where`), and the engine is told the rectangle as a share
    // of the raw frame while the destination is the displayed shape (see `Crop::frame_width`).
    //
    // The sidecar is held beside the shape rather than looked for again at the launch, which is
    // the whole of what it is here for: `video_sidecar` reads it from this cache entry, so the
    // launch draws a film beside a subtitle file without ever touching the folder again. The
    // derived files are here for the same reason, and they are read off the disk *now* rather
    // than when the extraction finishes, because both answers are one lookup for the launch and
    // the folder is what the next probe would ask again anyway.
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
            // The names the extraction's own command is built from, held so the launch that asks
            // for the pass needs no second read of the header (see `subtitle_codecs`).
            subtitle_codecs,
            attachment_codecs,
            // Nothing has failed yet as far as this probe knows: a failure is written by the
            // extraction thread into this very entry, and a probe that finds an entry answers
            // from it instead of running again (see the cache lookup at the top).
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
    // Cloned rather than moved, which is the whole of what dropping `Copy` costs: one string
    // copy per file, once, on the thread that was going to wait for two processes anyway.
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
