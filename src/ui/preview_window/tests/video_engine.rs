use super::*;

/// Manual probe of video routing on the real machine: for each `;`-separated path in
/// `RHP_VIDEO_PROBE`, prints the `ffplay_available`/`plays_video_natively` pair,
/// `HoverFacts::is_video`, `video_player::{can_play, plays}`, `probe_video_geometry`, `[video]`
/// membership, the `VideoRoute` reached (four arms), and for `VideoRoute::MediaEngine` a real
/// session's frame count plus a seek and a paused seek.
///
/// Ignored: reads real files and starts the media stack.
///
/// ```text
/// cargo test video_engine_probe -- --ignored --nocapture
/// ```
#[test]
#[ignore = "reads the files named in RHP_VIDEO_PROBE and starts the media stack"]
fn video_engine_probe() {
    let Ok(list) = std::env::var("RHP_VIDEO_PROBE") else {
        println!("set RHP_VIDEO_PROBE to one or more paths, separated by ';'");
        return;
    };

    // GOTCHA: `plays_video_natively()` is `!ffplay_available()`, not a decode answer — true means
    // FFmpeg's player is absent and the media engine is the only player. Printed beside
    // `ffplay_available` so the pair cannot read as contradictory; with FFmpeg installed the first
    // settles routing and the rest is for the record.
    println!(
        "ffmpeg installed = {}, so plays_video_natively = {}",
        crate::formats::codecs::ffplay_available(),
        crate::formats::codecs::plays_video_natively()
    );

    for path in list
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
        .map(PathBuf::from)
    {
        println!("\n--- {} ---", path.display());
        println!(
            "the preview is shown: {}",
            HoverFacts::read(&path).is_video()
        );

        let started = Instant::now();
        let can_play = video_player::can_play(&path);
        println!(
            "the engine can decode it: {can_play} ({} ms, uncached)",
            started.elapsed().as_millis()
        );
        println!(
            "and the router reads that back: {}",
            video_player::plays(&path)
        );

        let geometry = probe_video_geometry(&path);
        println!(
            "the geometry probe: {}",
            match &geometry {
                ProbedGeometry::Measured(geometry) => format!(
                    "{}x{}, duration {:?}",
                    geometry.width, geometry.height, geometry.duration
                ),
                ProbedGeometry::Unmeasurable => "nothing to measure".to_string(),
            }
        );
        println!(
            "and the name is one the `[video]` list asks the engine for: {}",
            named_as(&path, PreviewType::Videos)
        );
        println!(
            "so a preview of it is played by {}",
            match video_route(&path) {
                VideoRoute::MediaEngine => "the media engine Windows has",
                VideoRoute::Ffplay => "FFmpeg's player",
                VideoRoute::Mpv => "mpv",
                VideoRoute::NoPreview => "nothing at all, so there is no preview",
            }
        );

        // The route can pick the media engine while the engine still cannot draw the file:
        // `can_play` probes decoder/converter acceptance, not frames. Start a session the way the
        // preview does (volume 0 = muted, loop on), pull `copy_frame_into` frames, count them.
        if media_engine_plays(&path) {
            video_player::play(&path, 320, 240, 0, probed_picture(&path, 320, 240), true);
            println!("a session over it started: {}", video_player::is_playing());

            let mut pixels = Vec::new();
            let mut frames = 0;
            let waited = Instant::now();

            // A file the engine cannot draw yields no frame however long it is watched, and the app
            // only learns it at `FIRST_FRAME_GIVE_UP` (3 s in
            // `src/readers/video_player/playback.rs`). So wait 600 ms, then on to 3.6 s — past where
            // `failing_path()` becomes due.
            for limit in [600u64, 3600] {
                while waited.elapsed() < Duration::from_millis(limit) {
                    if video_player::copy_frame_into(&mut pixels).is_some() {
                        frames += 1;
                    }
                    std::thread::sleep(Duration::from_millis(10));
                }

                if frames > 0 {
                    break;
                }
            }

            println!(
                "and the engine drew {frames} frames of it in {} ms",
                waited.elapsed().as_millis()
            );

            // Seek 3.3 s into the session (past `SEEK_GIVE_UP`, 3 s of session age —
            // `src/readers/video_player/playback.rs::SEEK_GIVE_UP`) as a dragged pin bar would: a
            // seek still waiting on metadata past that bound is dropped, leaving a bar that does
            // nothing.
            if frames > 0 {
                while waited.elapsed() < Duration::from_millis(3300) {
                    video_player::copy_frame_into(&mut pixels);
                    std::thread::sleep(Duration::from_millis(10));
                }

                let target = video_player::duration()
                    .map(|duration| duration * 0.7)
                    .unwrap_or(7.0);

                video_player::seek(target);
                std::thread::sleep(Duration::from_millis(250));
                video_player::copy_frame_into(&mut pixels);

                println!(
                    "and a seek to {target:.2}s, asked {:.1}s into the session, reads back as {:?}",
                    waited.elapsed().as_secs_f32(),
                    video_player::position()
                );

                // Seek while paused (a bar dragged on a paused pin): the transport clock is the
                // app's own, but the picture must follow too — a frame handed over while the
                // engine is paused (`set_paused` clears `drawn`, forcing a redraw).
                let held_target = target * 0.3;
                video_player::set_paused(true);
                video_player::seek(held_target);

                let held = Instant::now();
                let mut held_frames = 0;
                while held.elapsed() < Duration::from_millis(400) {
                    if video_player::copy_frame_into(&mut pixels).is_some() {
                        held_frames += 1;
                    }
                    std::thread::sleep(Duration::from_millis(10));
                }

                println!(
                    "and a seek to {held_target:.2}s with the file paused drew {held_frames} frames and reads back as {:?}",
                    video_player::position()
                );

                video_player::set_paused(false);
            }

            if frames == 0 {
                let failing = video_player::failing_path();
                println!("and the engine failing at it reads as: {failing:?}");

                if let Some(failing) = failing {
                    video_player::mark_unplayable(&failing);
                }

                println!(
                    "so what plays it reads as {} (plays = {}, route = {:?})",
                    match video_route(&path) {
                        VideoRoute::MediaEngine => "the media engine Windows has",
                        VideoRoute::Ffplay => "FFmpeg's player",
                        VideoRoute::Mpv => "mpv",
                        VideoRoute::NoPreview => "nothing at all, so there is no preview",
                    },
                    video_player::plays(&path),
                    video_route(&path),
                );
            }

            video_player::stop();
        }
    }
}

/// `video_box` contract: unprobed -> `(office_preview::WAITING_BOX, office_preview::WAITING_BOX)`
/// (the hover waits for the probe); `Measured` -> the displayed shape; `Unmeasurable` ->
/// `(1920, 1080)` for `Ffplay | Mpv` and `None` (hover dropped) for `MediaEngine | NoPreview` —
/// cached, never re-probed.
#[test]
fn a_video_that_has_not_been_probed_waits_in_the_waiting_box() {
    // Unique temp path: `video_geometry_cache()` is process-global, so this test needs its own key.
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-video-tests")
        .join("probe-box");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("waited-for.mp4");
    std::fs::write(&path, b"a file the probe has not seen").expect("a written file");

    let key = VideoGeometryKey {
        path: path.clone(),
        version: file_version(&path),
    };
    assert!(
        cached_video_geometry(&path).is_none(),
        "nothing has probed this file"
    );
    assert_eq!(
        video_box(&path),
        Some((office_preview::WAITING_BOX, office_preview::WAITING_BOX)),
        "an unprobed video is placed as the wait for its probe"
    );

    // A measured answer places the hover at `geometry.width/height`, read from the cache (no
    // probe runs here).
    video_geometry_cache().insert(
        key.clone(),
        ProbedGeometry::Measured(VideoGeometry {
            width: 640,
            height: 360,
            frame_width: 640,
            frame_height: 360,
            crop: None,
            duration: None,
            subtitles: SubtitleStreams::default(),
            sidecar: None,
            derived: None,
            subtitle_codecs: Vec::new(),
            attachment_codecs: Vec::new(),
            subtitle_extraction_failed: false,
        }),
    );
    assert_eq!(video_box(&path), Some((640, 360)));

    // `Unmeasurable` is cached as answered: the 16:9 box where a player (`Ffplay`/`Mpv`) will be
    // handed the file anyway, `None` (drop) where no player takes it.
    video_geometry_cache().insert(key, ProbedGeometry::Unmeasurable);
    assert_eq!(
        video_box(&path),
        match video_route(&path) {
            VideoRoute::Ffplay | VideoRoute::Mpv => Some((1920, 1080)),
            VideoRoute::MediaEngine | VideoRoute::NoPreview => None,
        },
        "an unmeasurable video is placed at the 16:9 box where a player is what will play it, and dropped where no player will"
    );

    let _ = std::fs::remove_file(&path);
}

/// `resolve_video_engine` contract, asked with stub `installed`/`can_play` closures rather than the
/// machine's own: engine choice + fallback switch + install state + probed pixels decide the route.
///
/// `Best` with mpv installed walks `VIDEO_ENGINES` (mpv first, wins whenever it can play, whatever
/// the weight); `Best` without mpv and `Hybrid` use the size rule — `Ffmpeg` for a film above
/// `VIDEO_FFMPEG_ABOVE_PIXELS` or unmeasured (`None`), `Native` otherwise, mpv excluded. `Hybrid`
/// ignores the fallback switch. An explicit choice is alone with fallback off; with it on,
/// `Native`/`Ffmpeg` reach only the other of the pair (never mpv) while chosen `Mpv` reaches both.
/// A choice the machine cannot supply (`!installed(choice)`) is replaced by `Best` first — reachable
/// because the `Mpv`/`Ffmpeg` tray rows are picker submenus and never greyed (stale pick after an
/// uninstall); `Hybrid` also needs ffplay installed.
#[test]
fn a_video_is_played_by_whichever_engine_the_choice_and_the_machine_leave_to_it() {
    let all_installed = |_| true;
    let all_play = |_| true;
    let nothing_plays = |_| false;
    // Stub machine without mpv: every other engine installed; the pre-mpv answers.
    let without_mpv = |engine: VideoEngine| engine != VideoEngine::Mpv;
    let big = Some(VIDEO_FFMPEG_ABOVE_PIXELS + 1);
    let small = Some(VIDEO_FFMPEG_ABOVE_PIXELS - 1);

    // Best with mpv installed: mpv is first in `VIDEO_ENGINES` and wins for every file.
    for (pixels, what) in [
        (big, "a film above the threshold"),
        (small, "a film at or below it"),
        (None, "a film nobody measured"),
    ] {
        assert_eq!(
            resolve_video_engine(VideoEngine::Best, true, pixels, all_installed, all_play),
            Some(VideoEngine::Mpv),
            "{what} is played by mpv where the machine has one"
        );
    }

    // Hybrid: the size rule alone (mpv excluded, fallback switch ignored).
    assert_eq!(
        resolve_video_engine(VideoEngine::Hybrid, false, big, all_installed, all_play),
        Some(VideoEngine::Ffmpeg),
        "the hybrid is that rule whether or not the fallback is on, which is what it is for"
    );
    assert_eq!(
        resolve_video_engine(VideoEngine::Hybrid, true, small, all_installed, all_play),
        Some(VideoEngine::Native),
        "and mpv is not in it: a film at or below the threshold is drawn by the media engine"
    );
    assert_eq!(
        resolve_video_engine(VideoEngine::Hybrid, true, None, all_installed, all_play),
        Some(VideoEngine::Ffmpeg),
        "and a film nobody measured is handed over, since the probe that would have weighed it \
         could not read it"
    );
    assert_eq!(
        resolve_video_engine(
            VideoEngine::Hybrid,
            true,
            None,
            |engine| engine == VideoEngine::Native,
            all_play,
        ),
        Some(VideoEngine::Native),
        "unless there is no FFmpeg to hand it to, and the engine is all there is"
    );

    // Best without mpv: the size rule (threshold from `VIDEO_FFMPEG_ABOVE_PIXELS`).
    assert_eq!(
        resolve_video_engine(VideoEngine::Best, true, big, without_mpv, all_play),
        Some(VideoEngine::Ffmpeg),
        "a film above the threshold is handed to FFmpeg's player"
    );
    assert_eq!(
        resolve_video_engine(VideoEngine::Best, true, small, without_mpv, all_play),
        Some(VideoEngine::Native),
        "a film at or below it is drawn by the media engine"
    );

    // Explicit choice: itself, regardless of size.
    assert_eq!(
        resolve_video_engine(VideoEngine::Native, true, big, all_installed, all_play),
        Some(VideoEngine::Native),
        "a chosen media engine plays a large film itself rather than handing it over"
    );
    assert_eq!(
        resolve_video_engine(VideoEngine::Mpv, false, big, all_installed, all_play),
        Some(VideoEngine::Mpv),
        "and a chosen mpv plays it whether or not the fallback is on"
    );

    // No FFmpeg installed: the `Ffmpeg` candidate is retained away, leaving `Native`.
    assert_eq!(
        resolve_video_engine(
            VideoEngine::Best,
            true,
            big,
            |engine| engine == VideoEngine::Native,
            |engine| engine == VideoEngine::Native,
        ),
        Some(VideoEngine::Native),
        "a machine with no FFmpeg on it plays a large film with the media engine as well"
    );

    assert_eq!(
        resolve_video_engine(VideoEngine::Best, true, big, all_installed, nothing_plays),
        None,
        "a file no installed engine will take has no player at all, which is a preview-less video \
         rather than a broken one"
    );

    // Fallback switch: what an explicit `Native` does with a film it cannot play.
    assert_eq!(
        resolve_video_engine(VideoEngine::Native, false, small, all_installed, |engine| {
            engine == VideoEngine::Ffmpeg
        }),
        None,
        "with the fallback off a chosen engine that cannot play the file is the end of the rule, \
         so there is no preview of it"
    );
    assert_eq!(
        resolve_video_engine(VideoEngine::Native, true, small, all_installed, |engine| {
            engine == VideoEngine::Ffmpeg
        }),
        Some(VideoEngine::Ffmpeg),
        "with the fallback on the same file is played by the next engine of the order instead"
    );
    // Pre-mpv fall-through pair: explicit `Native`/`Ffmpeg` with fallback on never reaches mpv,
    // even when `can_play(Mpv)` is true.
    assert_eq!(
        resolve_video_engine(VideoEngine::Native, true, small, all_installed, |engine| {
            engine == VideoEngine::Ffmpeg || engine == VideoEngine::Mpv
        }),
        Some(VideoEngine::Ffmpeg),
        "an explicit native choice that cannot play the film reaches FFmpeg's player and never mpv"
    );
    // Chosen `Mpv` with fallback on is the exception: it falls through to both others.
    assert_eq!(
        resolve_video_engine(VideoEngine::Mpv, true, small, all_installed, |engine| {
            engine == VideoEngine::Ffmpeg || engine == VideoEngine::Native
        }),
        Some(VideoEngine::Ffmpeg),
        "a chosen mpv that cannot play the film falls through to FFmpeg's player"
    );
    assert_eq!(
        resolve_video_engine(VideoEngine::Mpv, true, small, all_installed, |engine| {
            engine == VideoEngine::Native
        }),
        Some(VideoEngine::Native),
        "and reaches the media engine past it"
    );

    assert_eq!(
        resolve_video_engine(
            VideoEngine::Ffmpeg,
            false,
            big,
            |engine| engine == VideoEngine::Native,
            |engine| engine == VideoEngine::Native,
        ),
        Some(VideoEngine::Native),
        "a choice naming an engine this machine has not got is answered as `Best`"
    );

    assert_eq!(
        resolve_video_engine(VideoEngine::Mpv, false, big, without_mpv, all_play),
        Some(VideoEngine::Ffmpeg),
        "mpv named on a machine without it is answered as `Best` too"
    );
}

/// `resolve_video_engine` returns the first installed candidate whose `can_play` is true, so a film
/// above the threshold on a machine with FFmpeg's player settles on `Ffmpeg` without asking
/// `can_play(Native)` — the media engine's decoder-chain probe (`video_player::plays`) is skipped
/// for a file FFmpeg's player takes anyway.
#[test]
fn the_media_engine_is_not_asked_where_the_route_settles_on_ffplay() {
    let engine = resolve_video_engine(
        VideoEngine::Best,
        true,
        Some(VIDEO_FFMPEG_ABOVE_PIXELS + 1),
        |engine| engine != VideoEngine::Mpv,
        |engine| match engine {
            VideoEngine::Ffmpeg => true,
            VideoEngine::Native => {
                panic!("the media engine was asked about a file FFmpeg's player takes anyway")
            }
            VideoEngine::Best | VideoEngine::Hybrid | VideoEngine::Mpv => false,
        },
    );

    assert_eq!(
        engine,
        Some(VideoEngine::Ffmpeg),
        "FFmpeg's player takes the file without the media engine being consulted"
    );
}

/// `probe_runs_ffmpeg` contract: `!engine_alone && ffplay_installed`, where `engine_alone` is
/// `Native` with either the fallback off (the closure is never called) or `engine_takes_the_film()`
/// true. Non-`Native` choices return `ffplay_installed`; no `ffplay` runs none of the passes.
#[test]
fn the_probe_runs_ffmpeg_for_every_choice_that_may_hand_the_film_over() {
    assert!(
        probe_runs_ffmpeg(VideoEngine::Best, true, true, || false),
        "the hybrid probe is what reads the size it decides on"
    );
    assert!(
        probe_runs_ffmpeg(VideoEngine::Hybrid, true, true, || false),
        "and it does the same as `Best`, which is the same rule"
    );
    assert!(
        probe_runs_ffmpeg(VideoEngine::Ffmpeg, false, true, || false),
        "an explicit FFmpeg choice is FFmpeg's player and needs its passes"
    );

    // Explicit `Native`: fallback off -> engine alone without asking the closure; fallback on -> the
    // closure is asked once, and FFmpeg's passes run only when the engine declines the film.
    assert!(
        !probe_runs_ffmpeg(VideoEngine::Native, false, true, || {
            panic!("the engine was asked with the fallback off")
        }),
        "a native choice with the fallback off runs none of FFmpeg's passes"
    );
    assert!(
        !probe_runs_ffmpeg(VideoEngine::Native, true, true, || true),
        "and one whose engine takes the film is alone with the fallback on too"
    );
    assert!(
        probe_runs_ffmpeg(VideoEngine::Native, true, true, || false),
        "but a film it will not take is handed on, so FFmpeg's passes run for the player that gets it"
    );

    assert!(
        !probe_runs_ffmpeg(VideoEngine::Best, true, false, || false),
        "a machine with no ffplay runs none of FFmpeg's passes"
    );
}

/// `video_hw::mpv_program` (via `codecs::resolve_mpv`): chosen `config.mpv_path` while it is a
/// file, else `installs.first()`; empty/whitespace-only is unpicked and falls back the same way.
/// Pure resolution — nothing is spawned here.
#[test]
fn a_launch_resolves_the_picked_mpv_through_the_same_seam() {
    let installs = vec![
        PathBuf::from("first-install").join("mpv.exe"),
        PathBuf::from("second-install").join("mpv.exe"),
    ];

    assert_eq!(
        video_hw::mpv_program("", &installs),
        Some(installs[0].clone()),
        "an empty setting is the first install found"
    );
    assert_eq!(
        video_hw::mpv_program("   ", &installs),
        Some(installs[0].clone()),
        "a setting that is only spaces is nobody's pick"
    );
    assert_eq!(
        video_hw::mpv_program(r"a-pick-that-has-gone\mpv.exe", &installs),
        Some(installs[0].clone()),
        "a picked path that has gone falls back to the first install"
    );

    let picked = std::env::current_exe().expect("this test's own executable");
    assert_eq!(
        video_hw::mpv_program(&picked.to_string_lossy(), &installs),
        Some(picked),
        "a picked path that is still a file is what a launch runs"
    );
}

/// `a_player_fallback_is_available` contract: `Mpv`/`Ffmpeg` -> `false`; `Native` -> fallback switch
/// && `ffplay_is_here()`; `Best`/`Hybrid` -> `ffplay_is_here()` (size rule ignores the fallback
/// switch). Where no fallback is available the hover retries the media engine picture-only instead
/// of handing the file to a player (`video_player::retry_video_only`; else `mark_unplayable`).
#[test]
fn a_player_fallback_is_available_only_where_one_would_take_the_film() {
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Native, true)));
    assert!(video_hw::a_player_fallback_is_available());
    stand_video_engine_in(Some((VideoEngine::Native, false)));
    assert!(
        !video_hw::a_player_fallback_is_available(),
        "an explicit Native with the fallback switch off stands alone"
    );
    stand_video_engine_in(Some((VideoEngine::Best, false)));
    assert!(
        video_hw::a_player_fallback_is_available(),
        "Best always walks the pair, whatever the fallback switch says"
    );
    stand_video_engine_in(Some((VideoEngine::Hybrid, false)));
    assert!(video_hw::a_player_fallback_is_available());
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    assert!(!video_hw::a_player_fallback_is_available());

    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Native, true)));
    assert!(
        !video_hw::a_player_fallback_is_available(),
        "no FFmpeg's player here is no fallback to hand a failing film to"
    );
    stand_video_engine_in(Some((VideoEngine::Best, true)));
    assert!(!video_hw::a_player_fallback_is_available());

    stand_video_engine_in(None);
    stand_ffplay_in(None);
    stand_mpv_in(None);
}
