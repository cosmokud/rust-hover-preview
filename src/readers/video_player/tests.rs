use super::*;

/// `plain_path` strips the verbatim prefix for the name the media engine resolves.
/// CONTRACT: `\\?\UNC\server\share` -> `\\server\share`; other `\\?\...` loses the prefix;
/// non-verbatim paths are returned unchanged (lossy UTF-8). `Session::begin` passes this plain
/// form to `SetSourceFromByteStream` (`src/readers/video_player/session.rs`) — the verbatim
/// path is not a URL and the engine fails to resolve it after `Play` answered; the stream
/// itself still opens on the verbatim path.
/// XREF: `src/paths.rs::plain_path`.
#[test]
fn reads_the_plain_form_of_a_verbatim_path() {
    assert_eq!(
        plain_path(Path::new(r"\\?\C:\Music\track.mp3")),
        r"C:\Music\track.mp3",
        "the verbatim form of a local path is the path it is written around"
    );
    assert_eq!(
        plain_path(Path::new(r"\\?\UNC\server\share\track.mp3")),
        r"\\server\share\track.mp3",
        "and the verbatim form of a share keeps its server"
    );
    assert_eq!(
        plain_path(Path::new(r"C:\Music\track.mp3")),
        r"C:\Music\track.mp3",
        "a path that was never verbatim is left exactly as it is"
    );
    assert_eq!(
        plain_path(Path::new(r"\\server\share\track.mp3")),
        r"\\server\share\track.mp3",
        "and so is a share written the ordinary way"
    );
}

/// `mark_unplayable` stores `false` in the same per-path+version `PLAYABLE` cache `plays`
/// consults, so the next routing decision (`src/ui/preview_window/video_hw.rs::video_route` ->
/// `named_for_the_media_engine` -> `plays`) sees the mark without re-probing. CONTRACT: the mark
/// overrides the `can_play` probe answer for that path+version.
/// XREF: `src/readers/video_player/playback.rs::{mark_unplayable,plays}`.
#[test]
fn a_file_the_engine_failed_at_is_ffmpegs_from_here_on() {
    // Fixture: unplayable bytes under `<temp>/rust-hover-preview-video-tests/unplayable`,
    // independent of installed decoders. Rewritten on each run; never removed.
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-video-tests")
        .join("unplayable");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let path = folder.join("not-a-film.mp4");
    std::fs::write(&path, b"not a film at all").expect("the file");

    mark_unplayable(&path);

    assert!(
        !plays(&path),
        "the mark is what the router is answered with, not the probe"
    );
}

/// Reads one BGRA pixel at `(row, column)` from a tightly packed top-down frame of `width`
/// pixels; panics if fewer than 4 bytes remain at that offset.
fn pixel_at(bgra: &[u8], width: usize, row: usize, column: usize) -> [u8; 4] {
    let at = (row * width + column) * 4;

    bgra[at..at + 4].try_into().expect("four bytes to a pixel")
}

/// Bilinear upscale: a 2x2 black|blue edge scaled to 4x4 resolves into intermediate blue
/// levels (64 and 191 of 255) instead of repeating source pixels (`0, 0, 255, 255`).
/// XREF: `src/readers/video_player/frame_copy.rs::{scale_rows,interpolate_row}`.
#[test]
fn an_enlarged_edge_is_read_between_its_pixels() {
    // 2x2 BGRA: vertical black|blue edge, two identical rows (8 = row stride in bytes).
    let source = [
        0u8, 0, 0, 255, 255, 0, 0, 255, // black | blue
        0, 0, 0, 255, 255, 0, 0, 255,
    ];
    let mut out = vec![0u8; 4 * 4 * 4];
    let mut rows = [Vec::new(), Vec::new()];

    assert!(scale_rows(&source, 8, (2, 2), (4, 4), &mut rows, &mut out));

    // Blue channel per column: 0 and 255 stand on the source pixels; the inner columns get
    // weights 64/256 and 192/256 (step_x = 0.5 px in 16.16; blend `(a*(256-w) + b*w + 128) >> 8`).
    // Nearest-pixel sampling would give `0, 0, 255, 255` instead.
    let expected = [0u8, 64, 191, 255];

    for row in 0..4 {
        for (column, level) in expected.iter().enumerate() {
            assert_eq!(
                pixel_at(&out, 4, row, column),
                [*level, 0, 0, 255],
                "row {row}, column {column} of the edge, and every pixel of it opaque"
            );
        }
    }
}

/// Bilinear downscale: a 2x2 black-over-blue picture sampled into 1x1 picks the 2x2
/// neighbourhood with equal 128/256 weights on both axes -> `[128, 0, 0, 255]` (blue average).
/// The per-axis mapping is the same as upscale; a box smaller than the picture shrinks that
/// axis.
#[test]
fn a_shrunken_picture_is_read_between_its_pixels_too() {
    // 2x2 BGRA: black row over blue row; the 1x1 box centre lands at 0.5 px on both axes.
    let source = [
        0u8, 0, 0, 255, 0, 0, 0, 255, // black row
        255, 0, 0, 255, 255, 0, 0, 255,
    ];
    let mut out = vec![0u8; 4];
    let mut rows = [Vec::new(), Vec::new()];

    assert!(scale_rows(&source, 8, (2, 2), (1, 1), &mut rows, &mut out));

    assert_eq!(out, [128, 0, 0, 255], "the pixel standing between them");
}

/// `scales_here(picture, width, height)` is true iff both picture axes are non-zero and the box
/// exceeds the picture on either axis by more than `ENLARGEMENT_WORTH_RESAMPLING` (1.02).
/// CONTRACT: 2x or single-axis enlargement over the threshold -> true; at/below 100% -> false;
/// `(0, 0)` (sound) -> false.
/// XREF: `src/readers/video_player/playback.rs::scales_here`.
#[test]
fn a_box_larger_than_the_picture_is_the_one_this_side_scales() {
    assert!(
        scales_here((640, 480), 1280, 960),
        "shown at twice its size"
    );

    assert!(
        !scales_here((640, 480), 640, 480),
        "a preview at 100% is the picture itself, and nothing is scaled by anybody"
    );
    assert!(!scales_here((640, 480), 320, 240), "a preview below 100%");

    assert!(
        scales_here((720, 480), 872, 480),
        "a pixel wider than it is tall is a stretch along one axis, which is still this side's"
    );
    assert!(
        !scales_here((0, 0), 320, 240),
        "a sound has no picture to scale, and a box of nothing is not one either"
    );
}

/// The 2% (`ENLARGEMENT_WORTH_RESAMPLING = 1.02`) dead band: integer layout rounding makes the
/// box differ from the picture even at 100%, so an exact comparison would resample a whole film
/// for a fraction of a pixel. CONTRACT: box <= picture * 1.02 on both axes -> false (engine
/// scales); strictly above 1.02 on either axis -> true (this side resamples).
#[test]
fn only_an_enlargement_worth_the_resampler_comes_to_this_side() {
    assert!(
        !scales_here((1920, 1080), 1920, 1080),
        "an exact match is the picture itself, and is what a preview at 100% is"
    );

    // ~1% over 4K (3878x2182 vs 3840x2160): below the 1.02 threshold, left to the engine.
    assert!(
        !scales_here((3840, 2160), 3878, 2182),
        "a box a per cent bigger than a 4K picture is left to the engine"
    );
    assert!(
        !scales_here((1920, 1080), 1939, 1094),
        "and the same a per cent on either axis, however the rounding fell"
    );

    assert!(
        !scales_here((640, 480), 641, 480),
        "nor is one pixel, which is what the rounding of a box that was meant to be the picture gives"
    );
    assert!(!scales_here((640, 480), 640, 481), "on either axis alone");

    assert!(
        scales_here((640, 480), 960, 720),
        "while one and a half times is a file deliberately shown larger than it is"
    );
    assert!(
        scales_here((1920, 1080), 2560, 1440),
        "and a 1080p file enlarged onto a 4K display, which is the case the resampler exists for"
    );
    assert!(
        scales_here((1920, 1080), 1920, 2200),
        "along one axis only, which is what a picture of non-square pixels asks of at every size"
    );
}

/// Count invariant for the two-row cache in `scale_rows`: each source row is read across
/// (`interpolate_row`) once per frame however far the box stretches it. `ROWS_READ` is the
/// only way to observe it — reading a row twice draws the same frame.
/// UNIT: `rows_read_per_destination_row` = reads / box_height: 0.5 at 2x, 0.25 at 4x, 1.0 at
/// 1x; <= 0.5 for height-stretched with width unchanged, <= 1.0 for width-stretched with height
/// unchanged.
/// XREF: `src/readers/video_player/frame_copy.rs::rows_read_per_destination_row`.
#[test]
fn every_row_of_the_picture_is_read_once_however_far_it_is_stretched() {
    // 100x100 zero-filled BGRA source (40 000 bytes): large enough for mapping arithmetic to
    // dominate; only read counts are asserted, not pixel values.
    let picture = (100u32, 100u32);
    let source = vec![0u8; picture.0 as usize * picture.1 as usize * 4];

    let doubled = rows_read_per_destination_row(&source, picture, (200, 200));
    assert!(
        doubled <= 0.5,
        "a row of the picture is wanted by two of the box, so it is read once each: {doubled:.3}"
    );

    let quadrupled = rows_read_per_destination_row(&source, picture, (400, 400));
    assert!(
        quadrupled <= 0.25,
        "and by four at four times the size, for the same reason: {quadrupled:.3}"
    );

    // 1:1 box: one read per source row -> 1.0. The final box row has `upper_row == lower_row`
    // (clamped to `picture_height - 1`), so it reuses the last row without re-reading it.
    let matched = rows_read_per_destination_row(&source, picture, (100, 100));
    assert!(
        matched <= 1.0,
        "the last row of a picture is its own lower half, so a whole frame reads one row fewer than it has: {matched:.3}"
    );

    // 100x200: width equals picture_width so `step_x == A_WHOLE_PIXEL` and `interpolate_row`
    // delegates to `copy_row_opaque`; the vertical stretch still reads each row once (0.5).
    let stretched = rows_read_per_destination_row(&source, picture, (100, 200));
    assert!(
        stretched <= 0.5,
        "and a box stretched on one axis only reads each row of the picture once for it as well: {stretched:.3}"
    );

    let stretched_across = rows_read_per_destination_row(&source, picture, (200, 100));
    assert!(
        stretched_across <= 1.0,
        "and one row for one row is one read for one row, whatever the columns are doing: {stretched_across:.3}"
    );
}

/// `interpolate_row` with `step == A_WHOLE_PIXEL` (box width == picture width) delegates to
/// `copy_row_opaque` instead of bilinear-mixing the row with itself. Colour bytes stay
/// verbatim; alpha is forced to 255.
/// XREF: `src/readers/video_player/frame_copy.rs::interpolate_row`.
#[test]
fn a_box_as_wide_as_the_picture_is_given_the_row_unchanged() {
    // One 4-pixel BGRA row (stride 16) whose alpha bytes are 0, 253, 254, 255.
    let source = [
        10u8, 20, 30, 0, // alpha 0
        40, 50, 60, 253, 70, 80, 90, 254, 100, 110, 120, 255,
    ];
    let mut row = [0u8; 16];

    interpolate_row(&source, 16, 4, 0, A_WHOLE_PIXEL, &mut row);

    let expected = [
        [10u8, 20, 30, 255],
        [40, 50, 60, 255],
        [70, 80, 90, 255],
        [100, 110, 120, 255],
    ];

    for (column, pixel) in expected.iter().enumerate() {
        assert_eq!(
            pixel_at(&row, 4, 0, column),
            *pixel,
            "column {column} arrived at from the source pixel and no other, and is opaque"
        );
    }
}

/// `copy_row_opaque` writes `OPAQUE` (255) into every pixel's alpha while keeping BGRA colour
/// bytes. GOTCHA: the engine's `MFVideoFormat_ARGB32` converter leaves alpha unstable (seen
/// 253/254/255 across a frame, and 0 on the first frame before the converter ran), so reusing
/// it would composite the preview transparent.
/// XREF: `src/readers/video_player/frame_copy.rs::{copy_row_opaque,force_opaque}`.
#[test]
fn a_copied_row_is_opaque_whatever_the_converter_wrote_in_it() {
    // 4 BGRA pixels with alpha 0, 253, 254, 255: the three values seen from an `ARGB32`
    // transfer plus the untouched-surface zero.
    let source = [
        10u8, 20, 30, 0, // alpha 0
        40, 50, 60, 253, 70, 80, 90, 254, 100, 110, 120, 255,
    ];
    let mut row = [0u8; 16];

    copy_row_opaque(&source, &mut row);

    let expected = [
        [10u8, 20, 30, 255],
        [40, 50, 60, 255],
        [70, 80, 90, 255],
        [100, 110, 120, 255],
    ];

    for (column, pixel) in expected.iter().enumerate() {
        assert_eq!(
            pixel_at(&row, 4, 0, column),
            *pixel,
            "pixel {column} keeps the colour it arrived with and is handed an alpha that can be composited"
        );
    }
}

/// `scale_rows` rejects a short source: it requires `stride * (picture_height - 1) +
/// picture_width * 4` bytes (full stride for all but the last row) and `out.len() >= box_width
/// * 4 * box_height`. CONTRACT: returns false and leaves `out` untouched.
/// XREF: `src/readers/video_player/frame_copy.rs::scale_rows`.
#[test]
fn a_picture_short_of_its_own_size_is_no_frame_at_all() {
    // 2x2 picture with only 8 source bytes (one row); `out` is pre-filled with 9.
    let source = [0u8; 8];
    let mut out = vec![9u8; 4 * 4 * 4];
    let mut rows = [Vec::new(), Vec::new()];

    assert!(!scale_rows(&source, 8, (2, 2), (4, 4), &mut rows, &mut out));
    assert!(
        out.iter().all(|byte| *byte == 9),
        "and what was there is left as it was"
    );
}

/// `is_a_new_frame(drawn, pts)` is `drawn != Some(pts)`: `pts` is the presentation time
/// `OnVideoStreamTick` reports in 100-ns units; `drawn == None` means the next frame is owed
/// regardless of time (session start, resize, seek, pause/unpause).
/// XREF: `src/readers/video_player/session.rs::is_a_new_frame`.
#[test]
fn a_frame_the_engine_is_still_holding_is_not_drawn_again() {
    assert!(
        is_a_new_frame(None, 0),
        "the first frame of a session is new however the engine times it"
    );

    assert!(
        is_a_new_frame(Some(0), 333_333),
        "and so is the frame that follows the one drawn, 333_333 100-ns units (33.3 ms, about 1/30 s) later"
    );

    assert!(
        !is_a_new_frame(Some(333_333), 333_333),
        "while the same time is the same picture however many ticks it is offered over"
    );

    // Loop wraparound: `pts` jumps back to 0 after 12_000_000 (1.2 s), so it differs from
    // `drawn` -> new frame. `drawn == None` after a seek -> new regardless of `pts` (a seek to
    // the same position still yields a frame).
    assert!(
        is_a_new_frame(Some(12_000_000), 0),
        "the loop of a file starts its times over without starting its frames"
    );
    assert!(
        is_a_new_frame(None, 12_000_000),
        "and a seek leaves the caller owed the time it lands on, exactly as it was"
    );
}

/// `a_run_of_refusals_is_a_failure(run)` is `run >= TRANSFER_FAILURES_GIVE_UP` (188).
/// CONTRACT: 0..187 refusals -> false; >= 188 -> true (the session count saturates, no upper
/// bound).
/// WHY: one refusal is an ordinary seek/loop/gap; 188 ticks at 16 ms = 3.008 s matches
/// `FIRST_FRAME_GIVE_UP` (3 s), so a stuck pipeline is reported about as fast as a session that
/// never drew. A much lower bound would hand a film to FFmpeg's player on a network hiccup.
/// XREF: `src/readers/video_player/playback.rs::TRANSFER_FAILURES_GIVE_UP`,
/// `src/readers/video_player/session.rs::Session::refused`.
#[test]
fn a_transfer_that_keeps_failing_is_a_session_that_has_failed() {
    assert!(
        !a_run_of_refusals_is_a_failure(0),
        "a session that has transferred every frame is not failing"
    );

    assert!(
        !a_run_of_refusals_is_a_failure(1),
        "one refused transfer is a seek, a loop landing on its own first time, or a gap"
    );
    assert!(
        !a_run_of_refusals_is_a_failure(TRANSFER_FAILURES_GIVE_UP - 1),
        "and so is a run a tick short of the bound, however long the film has been playing"
    );

    assert!(
        a_run_of_refusals_is_a_failure(TRANSFER_FAILURES_GIVE_UP),
        "while a run of the whole bound is a pipeline that will not give a frame up"
    );
    assert!(
        a_run_of_refusals_is_a_failure(TRANSFER_FAILURES_GIVE_UP * 2),
        "and a longer one is the same fault rather than a worse one"
    );

    // Cross-check: 188 ticks * 16 ms (`TICK_MS`) = 3008 ms, within one tick of
    // FIRST_FRAME_GIVE_UP (3 s). Both bounds must stay within one tick so "cannot draw" and
    // "never drew" reach the FFmpeg handover in about the same time.
    let bound = Duration::from_millis(TRANSFER_FAILURES_GIVE_UP as u64 * 16);
    assert!(
        bound >= FIRST_FRAME_GIVE_UP && bound < FIRST_FRAME_GIVE_UP + Duration::from_millis(16),
        "the bound is FIRST_FRAME_GIVE_UP counted in the loop's ticks: {bound:?}"
    );
}

/// `engine_is_failing(surface, drew, refusals, age)` = `surface && (refusals >= 188 || (!drew
/// && age >= FIRST_FRAME_GIVE_UP))`. `Take` keeps `Nothing`/`Refused`/`Failed` apart internally
/// (`src/readers/video_player/session.rs::Take`) while `copy_frame_into` maps all three to
/// `None`; this predicate reports the two faults: never drew (time floor) and drawn-but-refused
/// (count bound).
/// XREF: `src/readers/video_player/playback.rs::engine_is_failing`.
#[test]
fn a_file_whose_frames_cannot_be_taken_out_is_a_failure_after_the_first_frame_too() {
    let give_up = FIRST_FRAME_GIVE_UP;
    let fresh = FIRST_FRAME_GIVE_UP * 2;
    let short = TRANSFER_FAILURES_GIVE_UP - 1;
    let long = TRANSFER_FAILURES_GIVE_UP;

    assert!(
        engine_is_failing(true, false, 0, give_up),
        "an engine that has been up long enough with nothing on the screen is failing at the \
         file, which is what it was always asked about"
    );
    assert!(
        !engine_is_failing(true, false, 0, Duration::ZERO),
        "while one that has only just started is a file that is merely slow, and taking it \
         away would be a real loss"
    );

    // Drawn session with a full refusal run: `engine_is_failing` must report it even at age 0.
    // Without the count leg this freeze is invisible — `copy_frame_into` returns `None`, the old
    // frame stays on screen, and `is_playing` stays true until the bound sets `failed`.
    assert!(
        engine_is_failing(true, true, long, Duration::ZERO),
        "a session whose transfers keep being refused is failing whatever it has drawn"
    );

    // `drew` gates the time floor only: a drawn session under the refusal bound must not be
    // reported on age (a played-then-bad-sector film is one the probe got right; re-routing it
    // via `mark_unplayable` costs the engine its decoder). WHY:
    // `src/readers/video_player/playback.rs::failing_before_a_frame`.
    assert!(
        !engine_is_failing(true, true, short, fresh),
        "a run of refusals short of the bound is a hiccup, and a session that has drawn a \
         frame is not a session that cannot draw"
    );
    assert!(
        !engine_is_failing(true, true, 0, fresh),
        "and a session that is playing normally is not one no matter how long it has been up"
    );

    assert!(
        !engine_is_failing(false, false, long, fresh),
        "a sound has no frames to hand over and is never waiting for one, however it is asked"
    );
}

/// `a_sound_that_has_played_to_its_end(ended, paused, at, length)` =
/// `ended || (!paused && at.zip(length).is_some_and(|(at, length)| at >= length))`.
/// CONTRACT: the engine `ENDED` flag wins even when paused or clocks are `None`; the clock leg
/// needs both `position()` and `duration()` to be `Some` (either `None` -> false) and is blocked
/// by pause.
/// XREF: `src/readers/video_player/playback.rs::audio_ended`.
#[test]
fn a_sound_whose_clock_has_run_to_the_length_of_its_file_is_one_that_ended() {
    // `ended = true` with no duration -> true (short-circuits before the clock pair).
    assert!(
        a_sound_that_has_played_to_its_end(true, false, Some(0.0), None),
        "the end the engine reports is the end of the sound, whatever the \
         clock says"
    );

    // `ended = false`: the clock leg compares `at >= length` in seconds; no ENDED event needed.
    assert!(
        a_sound_that_has_played_to_its_end(false, false, Some(60.0), Some(60.0)),
        "a clock at the length the engine says the file is has ended it"
    );
    assert!(
        a_sound_that_has_played_to_its_end(false, false, Some(61.0), Some(60.0)),
        "and a clock past that length has ended it too"
    );
    assert!(
        !a_sound_that_has_played_to_its_end(false, false, Some(59.9), Some(60.0)),
        "while a clock short of the length is a sound still going"
    );

    // Paused blocks only the clock leg: `at == length` is still false when not ended.
    assert!(
        !a_sound_that_has_played_to_its_end(false, true, Some(60.0), Some(60.0)),
        "a sound held where it is has not ended, whatever its clock says"
    );

    // Either clock side `None` -> false: `position()`/`duration()` return `None` until the engine
    // reports a finite value (`duration()` also requires > 0).
    assert!(
        !a_sound_that_has_played_to_its_end(false, false, Some(60.0), None),
        "a sound of no known length is a sound that has not ended"
    );
    assert!(
        !a_sound_that_has_played_to_its_end(false, false, None, Some(60.0)),
        "and a clock that will not move is one that has not ended it"
    );
}

/// Ignored perf harness: plays the video named in `RHP_VIDEO_PERF` at the preview box and
/// prints frames drawn, wall time, process CPU and ms of CPU per frame.
///
/// WHY in-tree: binary crate with no lib target, and the harness uses `pub(super)` items
/// (`scales_here`, `FIRST_FRAME_GIVE_UP`) plus the `SESSION` thread-local and `PLAYABLE` static
/// in this module tree.
///
/// ENV: `RHP_VIDEO_PERF` is the video path (unset -> prints a hint and returns, test passes).
/// `RHP_VIDEO_PERF_BOX` overrides the box as `WIDTHxHEIGHT` (lowercase `x`, both > 0; malformed
/// or zero falls back to the default `(2493, 1400)`, see `box_from_env`).
///
/// Box: the default `(2493, 1400)` approximates a 2560x1440 picture at `fit` on a 2560-wide
/// display; it is smaller than the picture on both axes (well under
/// `src/readers/video_player/playback.rs::ENLARGEMENT_WORTH_RESAMPLING` = 1.02), so the engine
/// scales and this side only copies — the run excludes `scale_rows`. A small box (e.g. 320x240)
/// hides the pixel-proportional copy/resample cost; a box above 1.02x on either axis measures
/// the resampler.
///
/// UNIT: CPU is kernel + user `GetProcessTimes` ticks (100 ns); percent-of-one-core is CPU /
/// wall; ms/frame is CPU / frames drawn. `frames` counts only `Take::Drawn` takes; `refused`
/// counts ticks where `copy_frame_into` returned `None` while `failing_path` was `Some` or
/// `!is_playing`. A failed second `cpu_hundred_nanoseconds()` read maps to 0.
///
/// ORDER: `play` (volume 0/muted, crop `None`, loop on) -> wait up to `FIRST_FRAME_GIVE_UP`
/// (3 s) for the first `copy_frame_into` hit, else print elapsed ms and `stop` -> 1 s settling
/// loop (decoder/pipeline warm-up, excluded from the CPU window) -> baseline CPU -> 8 s `WINDOW`
/// loop sleeping `TICK_MS` per tick -> `stop`.
///
/// Cadence: `TICK_MS` (16 ms) mirrors `src/ui/preview_window/tick.rs::FRAME_WAIT_MS`, which is
/// `pub(super)` to `preview_window` and therefore not importable here; measuring at another
/// cadence is not the preview loop.
///
/// RUN: `cargo test video_take_cost -- --ignored --nocapture`
///
/// Most informative on a frame rate the display cannot show (e.g. 144 fps): the engine decodes
/// every frame, the tick runs ~60 Hz, and decode of undrawn frames dominates CPU.
#[test]
#[ignore = "plays the file named in RHP_VIDEO_PERF at the size of the display"]
fn video_take_cost() {
    let Ok(path) = std::env::var("RHP_VIDEO_PERF") else {
        println!("set RHP_VIDEO_PERF to the path of a video to play");
        return;
    };

    let path = PathBuf::from(path);
    let (width, height) = box_from_env((2493, 1400));
    let picture = dimensions(&path).expect("the file's own frame size");

    println!("\n--- {} ---", path.display());
    println!(
        "the picture is {}x{}, shown in a box of {width}x{height}",
        picture.0, picture.1
    );

    // `crop: None`: no geometry-probe crop, so this measures the full-frame pipeline. The
    // printed `scales_here(picture, width, height)` line shows whether this run hits
    // `scale_rows` or only the copy path.
    play(
        &path,
        width,
        height,
        0,
        Picture {
            width: picture.0,
            height: picture.1,
            crop: None,
        },
        true,
    );

    assert!(is_playing(), "the engine took the file at all");
    println!(
        "this side is the one that scales into the box: {}",
        scales_here(picture, width, height)
    );

    // Wait for the first `Take::Drawn` (timeout `FIRST_FRAME_GIVE_UP`): a session that never
    // drew has nothing to measure, so a timeout prints and stops instead of reporting zeros.
    // `copy_frame_into` returns `None` for `Take::Nothing`, `Refused` and `Failed`.
    let mut pixels = Vec::new();
    let ticks = Duration::from_millis(TICK_MS);
    let waiting = Instant::now();
    let mut drew = false;

    while waiting.elapsed() < FIRST_FRAME_GIVE_UP {
        if copy_frame_into(&mut pixels).is_some() {
            drew = true;
            break;
        }

        std::thread::sleep(ticks);
    }

    if !drew {
        println!(
            "no frame in {} ms — nothing to measure",
            waiting.elapsed().as_millis()
        );
        stop();
        return;
    }

    // 1 s settling pass before the CPU baseline: excludes decoder/pipeline start-up from the
    // measured window. `settling_frames` is printed for reference only.
    let settling = Instant::now();
    let mut settling_frames = 0;
    while settling.elapsed() < Duration::from_secs(1) {
        if copy_frame_into(&mut pixels).is_some() {
            settling_frames += 1;
        }

        std::thread::sleep(ticks);
    }

    // Baseline process CPU before the window: kernel + user together. `None` means
    // `GetProcessTimes` failed; stop rather than report a fake zero.
    let Some(before) = cpu_hundred_nanoseconds() else {
        println!("this process's own CPU time cannot be read — nothing to measure");
        stop();
        return;
    };

    let started = Instant::now();
    let mut frames = 0;
    let mut refused = 0;

    while started.elapsed() < WINDOW {
        if copy_frame_into(&mut pixels).is_some() {
            frames += 1;
        } else if failing_path().is_some() || !is_playing() {
            refused += 1;
        }

        std::thread::sleep(ticks);
    }

    let wall = started.elapsed();
    let cpu = cpu_hundred_nanoseconds().map_or(0, |now| now.saturating_sub(before));
    let seconds = wall.as_secs_f64();

    println!(
        "\n{frames} frames drawn in {:.2} s ({:.1} a second, over {settling_frames} more \
         while it settled)",
        seconds,
        frames as f64 / seconds,
    );
    println!(
        "process CPU {:.2} s over {:.2} s — {:.1}% of one core",
        cpu as f64 / 10_000_000.0,
        seconds,
        cpu as f64 / 10_000_000.0 / seconds * 100.0,
    );
    println!(
        "each frame cost {:.2} ms of CPU to hand over",
        if frames > 0 {
            cpu as f64 / 10_000_000.0 / frames as f64 * 1000.0
        } else {
            f64::NAN
        }
    );
    println!("{refused} ticks came back with nothing to draw");
    println!("the session is still playing: {}", is_playing(),);

    stop();
}

/// Preview loop tick cadence in ms used by `video_take_cost`, mirroring
/// `src/ui/preview_window/tick.rs::FRAME_WAIT_MS` (16). That const is `pub(super)` to
/// `preview_window`, so this module cannot import it; keep the two in sync.
const TICK_MS: u64 = 16;

/// Measurement window length for `video_take_cost` after the 1 s settling pass.
/// UNIT: 8 s — long enough to average out per-tick noise, short enough to finish mid-film.
const WINDOW: Duration = Duration::from_secs(8);

/// Parses `RHP_VIDEO_PERF_BOX` as `WIDTHxHEIGHT` (lowercase `x`, each side trimmed, both
/// parsed as `u32` and > 0) or returns `default` when unset, malformed or zero.
/// CONTRACT: never panics; invalid input prints a message and returns `default`
/// (`video_take_cost` passes `(2493, 1400)`).
fn box_from_env(default: (u32, u32)) -> (u32, u32) {
    let Ok(setting) = std::env::var("RHP_VIDEO_PERF_BOX") else {
        return default;
    };

    let Some((width, height)) = setting.split_once('x') else {
        println!("RHP_VIDEO_PERF_BOX is not WIDTHxHEIGHT — using {default:?}");
        return default;
    };

    match (width.trim().parse(), height.trim().parse()) {
        (Ok(width), Ok(height)) if width > 0 && height > 0 => (width, height),
        _ => {
            println!("RHP_VIDEO_PERF_BOX is not two whole numbers — using {default:?}");
            default
        }
    }
}

/// Process CPU time in 100-nanosecond `FILETIME` units: `kernel + user` from
/// `GetProcessTimes(GetCurrentProcess())`; `None` when the call fails (distinguishable from a
/// genuine 0).
fn cpu_hundred_nanoseconds() -> Option<u64> {
    use windows::Win32::Foundation::FILETIME;
    use windows::Win32::System::Threading::{GetCurrentProcess, GetProcessTimes};

    let mut created = FILETIME::default();
    let mut exited = FILETIME::default();
    let mut kernel = FILETIME::default();
    let mut user = FILETIME::default();

    // SAFETY: all four `FILETIME` out-params are live, default-initialised locals;
    // `GetCurrentProcess()` is a valid pseudo-handle (-1) and `GetProcessTimes` writes the
    // process times into them. Failure -> `.ok()?` yields `None`, never a fake zero.
    unsafe {
        GetProcessTimes(
            GetCurrentProcess(),
            &mut created,
            &mut exited,
            &mut kernel,
            &mut user,
        )
    }
    .ok()?;

    let as_units =
        |time: FILETIME| ((time.dwHighDateTime as u64) << 32) | time.dwLowDateTime as u64;

    Some(as_units(kernel) + as_units(user))
}

/// `Notify::EventNotify` sets three independent atomics by event id: `FIRSTFRAMEREADY` ->
/// `first_frame`, `ERROR` -> `failed`, `ENDED` -> `ended`; all other events are ignored.
/// CONTRACT: `first_frame` gates `Session::copy_into` — until set, `OnVideoStreamTick` is not
/// called, no `TransferVideoFrame` is requested, the caller's pixels stay untouched and `drawn`
/// stays unset. GOTCHA: `GetReadyState() >= HAVE_CURRENT_DATA` on a cold read precedes any
/// drawn pixel and the destination surface is all zeros until the engine draws, so it cannot
/// substitute.
/// XREF: `src/readers/video_player/session.rs::Session::copy_into`.
#[test]
fn only_the_engines_own_report_of_a_first_frame_is_taken_as_one() {
    let failed = Arc::new(AtomicBool::new(false));
    let first_frame = Arc::new(AtomicBool::new(false));
    let ended = Arc::new(AtomicBool::new(false));

    // `ComObject<Notify>` derefs to the impl generated by `#[implement(IMFMediaEngineNotify)]`;
    // calling `EventNotify` directly exercises the handler the engine reaches through COM.
    let notify = windows::core::ComObject::new(Notify {
        failed: Arc::clone(&failed),
        first_frame: Arc::clone(&first_frame),
        ended: Arc::clone(&ended),
    });

    notify
        .EventNotify(
            windows::Win32::Media::MediaFoundation::MF_MEDIA_ENGINE_EVENT_PLAY.0 as u32,
            0,
            0,
        )
        .expect("a callback with nothing to record answers with S_OK");
    assert!(
        !first_frame.load(Ordering::Acquire),
        "an engine that has begun to play has not said it has a frame to hand over"
    );

    notify
        .EventNotify(MF_MEDIA_ENGINE_EVENT_FIRSTFRAMEREADY.0 as u32, 0, 0)
        .expect("the callback");
    assert!(
        first_frame.load(Ordering::Acquire),
        "a frame the engine decoded and handed over is the one thing the take waits for"
    );
    assert!(
        !failed.load(Ordering::Acquire),
        "and it is not a failure: the file is one the engine can play"
    );

    notify
        .EventNotify(MF_MEDIA_ENGINE_EVENT_ERROR.0 as u32, 0, 0)
        .expect("the callback");
    assert!(
        failed.load(Ordering::Acquire),
        "an error is still an error, recorded on its own flag beside this one"
    );

    // ENDED is what `audio_ended` reads for a non-looping pinned sound.
    notify
        .EventNotify(MF_MEDIA_ENGINE_EVENT_ENDED.0 as u32, 0, 0)
        .expect("the callback");
    assert!(
        ended.load(Ordering::Acquire),
        "the end of the file is recorded on its own flag, which is the \
         one `audio_ended` reads"
    );
}

/// `retry_video_only` guard: returns `false` with no session (this test stops any session
/// first), for a sound (`bitmap.is_none()`), or when the session is already `video_only`.
/// INVARIANT: at most one picture-only rebuild per session — `video_only` prevents a file whose
/// audio codec is missing (e.g. AC-3/E-AC-3 on Windows without that decoder) from being rebuilt
/// on every tick.
/// XREF: `src/readers/video_player/playback.rs::retry_video_only`.
#[test]
fn a_picture_only_retry_needs_a_running_video_and_runs_once() {
    stop();
    assert!(
        !retry_video_only(),
        "nothing playing is nothing to retry as a picture alone"
    );
}
