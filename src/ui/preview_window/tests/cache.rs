use super::*;

/// A frame of `bytes` pixels, for a cache to hold.
fn a_frame_of(bytes: usize) -> Arc<ImageFrame> {
    Arc::new(ImageFrame::new(vec![0u8; bytes], 1, 1, 0))
}

/// A cache key for a file that is not there, named so a test can say which frame it is
/// looking at.
fn a_cache_key_for(name: &str) -> ImageCacheKey {
    ImageCacheKey {
        path: PathBuf::from(format!(r"C:\pictures\{name}")),
        version: FileVersion {
            modified: None,
            len: 0,
        },
        width: 1,
        height: 1,
        metadata: 0,
    }
}

/// What one frame and its key, entry and table slot are accounted as.
fn a_cache_cost(name: &str, pixels: usize) -> usize {
    image_cache_entry_bytes(&a_cache_key_for(name), &a_frame_of(pixels))
}

/// A cache holding one frame per name, each `bytes` long, stored in that order so that
/// `first` is the least recently used and `last` the most.
///
/// A cache of its own rather than the process-wide one, because the trim takes one as an
/// argument for exactly this reason: it is a decision about a set of frames and a number,
/// and the number comes from the configuration at every call so that an edit in the tray
/// applies without a restart (see `image_cache_limit_bytes`).
fn a_cache_of(names: &[(&str, usize)]) -> ImageCache {
    let mut cache = ImageCache::default();
    for (name, pixels) in names {
        image_cache_put_into(
            &mut cache,
            a_cache_key_for(name),
            a_frame_of(*pixels),
            usize::MAX,
        );
    }
    cache
}

/// The names a cache still holds, least recently used first.
///
/// Read in the order the trim decides in rather than in whatever order a hash map iterates,
/// because the order *is* the policy: a test that could not see it would pass against a
/// cache that dropped frames by some other rule entirely.
fn held_by_a_cache(cache: &ImageCache) -> Vec<String> {
    let mut held: Vec<String> = cache
        .entries
        .iter_mru()
        .map(|(key, _)| {
            key.path
                .file_name()
                .unwrap_or_default()
                .to_string_lossy()
                .into_owned()
        })
        .collect();
    held.reverse();
    held
}

/// The frame least recently used is the one dropped, and the rest are kept whatever their
/// sizes are.
///
/// This is the whole policy, and it is the opposite of the two rules it is not: a cache of
/// decoded frames that dropped the largest keeps re-decoding the file the user has just
/// moved on from — a 4K photograph is evicted by a 32-pixel icon, so the preview the user
/// is looking at is decoded again on every re-hover — and a cache that dropped by insertion
/// order evicts a frame that is being looked at right now in favour of one nobody has asked
/// for since the file was first hovered.
///
/// The budget is bytes rather than entries for the same reason: what this app runs out of is
/// memory, and a frame at the size of a display is 33 MB while the icon is a few kilobytes.
#[test]
fn the_frame_least_recently_used_is_the_one_dropped() {
    let mut cache = a_cache_of(&[
        ("oldest.png", 4_000),
        ("middle.png", 100),
        ("newest.png", 4_000),
    ]);

    // A budget that only two of the three fit inside, and the big ones are the ones that do
    // not fit — so a size-based rule would drop them and this rule does not.
    image_cache_trim(&mut cache, 5_000);

    assert_eq!(
        held_by_a_cache(&cache),
        vec!["middle.png", "newest.png"],
        "the frame nobody has asked for since it was first decoded is the one that goes, \
             whatever its size"
    );
    assert_eq!(
        cache.bytes,
        a_cache_cost("middle.png", 100) + a_cache_cost("newest.png", 4_000),
        "and the accounting is what is left, not what was held"
    );
}

/// A budget of zero means "hold nothing", and every other budget means what it says.
///
/// Zero is the one value a loop could spin on: `image_cache_trim` drops until the cache fits
/// inside the limit, and a cache that cannot be emptied would leave it dropping nothing with
/// the budget still unmet. That is why the loop breaks on an empty cache rather than asking
/// again, and it is the half of the trim that is a decision rather than arithmetic.
#[test]
fn a_budget_of_zero_empties_the_cache_rather_than_looping() {
    let mut cache = a_cache_of(&[("a.png", 4_000), ("b.png", 4_000), ("c.png", 4_000)]);

    image_cache_trim(&mut cache, 0);

    assert!(
        cache.entries.is_empty(),
        "`image_cache_mb = 0` means hold nothing, rather than hold everything until \
             something else is stored"
    );
    assert_eq!(
        cache.bytes, 0,
        "and nothing is still counted against the budget"
    );

    // And a budget the cache already fits inside drops nothing, which is the other direction
    // the loop has to get right.
    let mut cache = a_cache_of(&[("a.png", 100)]);
    image_cache_trim(&mut cache, 1_000_000);
    assert_eq!(held_by_a_cache(&cache), vec!["a.png"]);
    assert_eq!(cache.bytes, a_cache_cost("a.png", 100));
}

/// A budget that lands between two frames drops exactly as many as it takes, and stops.
///
/// The eviction is by a whole frame rather than a whole byte, so a budget that cannot be hit
/// exactly is overshot downwards rather than approximated: the alternative is dropping the
/// frame *after* the one that crossed the line, which frees memory in units of tens of
/// megabytes and frees far more than the budget was short by.
#[test]
fn the_budget_is_hit_by_whole_frames_and_no_further() {
    let mut cache = a_cache_of(&[("a.png", 1_000), ("b.png", 1_000), ("c.png", 1_000)]);

    // Room for two of three, and the third is dropped: exactly as many as it takes.
    image_cache_trim(&mut cache, 2_500);
    assert_eq!(held_by_a_cache(&cache), vec!["b.png", "c.png"]);

    // Room for one and a half, which no whole frame fits into twice over: one is dropped,
    // and dropping a second would free 1000 bytes the budget did not ask for.
    image_cache_trim(&mut cache, 1_500);
    assert_eq!(held_by_a_cache(&cache), vec!["c.png"]);
    assert_eq!(cache.bytes, a_cache_cost("c.png", 1_000));
}

/// **The entry ceiling is a bound beside the byte budget**, and it drops the least recently used
/// frame rather than growing the table without end. A sweep of thousands of tiny pictures must
/// not hold thousands of keys and buckets even when their pixels are a few kilobytes in total.
#[test]
fn the_entry_ceiling_holds_the_cache_to_2048_frames() {
    let mut cache = ImageCache::default();
    let over = IMAGE_CACHE_MAX_ENTRIES + 5;

    for index in 0..over {
        let name = format!("frame-{index}.png");
        image_cache_put_into(
            &mut cache,
            a_cache_key_for(&name),
            a_frame_of(4),
            usize::MAX,
        );
    }

    assert_eq!(
        cache.entries.len(),
        IMAGE_CACHE_MAX_ENTRIES,
        "the cache holds no more than the ceiling"
    );
    assert!(
        !cache.entries.contains_key(&a_cache_key_for("frame-0.png")),
        "and the frames that crossed it are the ones nobody has asked for since"
    );
    assert!(
        cache
            .entries
            .contains_key(&a_cache_key_for(&format!("frame-{}.png", over - 1))),
        "while the newest frame is still held"
    );

    let expected: usize = (over - IMAGE_CACHE_MAX_ENTRIES..over)
        .map(|index| a_cache_cost(&format!("frame-{index}.png"), 4))
        .sum();
    assert_eq!(
        cache.bytes, expected,
        "and the bytes of what the ceiling dropped are not still counted"
    );
}

/// **The key, the structures and the table slot are counted beside the pixels.** A cache of
/// small frames is not free just because its pixels are: accounting only for `pixels.len()`
/// understated what a sweep of tiny icons left in memory.
#[test]
fn the_cache_counts_the_key_and_the_table_slot_beside_the_pixels() {
    let key = a_cache_key_for("overhead.png");
    let frame = a_frame_of(1_024);
    let bytes = image_cache_entry_bytes(&key, &frame);

    assert!(
        bytes > frame.pixels.len(),
        "an entry costs its pixels plus what holds them"
    );
    assert_eq!(
        bytes,
        frame.pixels.len()
            + key.path.as_os_str().len()
            + std::mem::size_of::<ImageCacheKey>()
            + std::mem::size_of::<ImageCacheEntry>()
            + IMAGE_CACHE_BUCKET_OVERHEAD,
        "the key's path, both structures and one table slot are all accounted"
    );

    let cache = a_cache_of(&[("overhead.png", 1_024)]);
    assert_eq!(
        cache.bytes, bytes,
        "and the pool counts the entry the same way"
    );
}

/// **A hit makes a frame the most recent, and the eviction takes the oldest in O(1) order.** The
/// lookup walks the cache's own least-recently-used links rather than scanning or cloning keys.
#[test]
fn a_hit_makes_a_frame_the_most_recent_and_the_oldest_is_evicted() {
    let mut cache = a_cache_of(&[("a.png", 1_000), ("b.png", 1_000), ("c.png", 1_000)]);

    assert!(
        image_cache_get_from(&mut cache, &a_cache_key_for("a.png"), usize::MAX).is_some(),
        "the oldest frame is still held"
    );

    // Room for two entries: the one just asked for is kept and the one nobody has asked for
    // since is the one dropped.
    image_cache_trim(&mut cache, 2_500);
    assert_eq!(
        held_by_a_cache(&cache),
        vec!["c.png", "a.png"],
        "the hit frame survives and the frame between the two is evicted"
    );
}

/// **A clear empties the pool and gives back the bytes it was accounting**, and the cache can be
/// filled fresh afterwards.
#[test]
fn clearing_the_cache_gives_its_frames_and_bytes_back() {
    let mut cache = a_cache_of(&[("a.png", 4_000), ("b.png", 4_000)]);
    assert!(cache.bytes > 8_000);

    image_cache_clear(&mut cache);

    assert!(cache.entries.is_empty(), "every frame is given back");
    assert_eq!(
        cache.bytes, 0,
        "and nothing is still counted against the budget"
    );
    assert_eq!(
        cache.entries.capacity(),
        IMAGE_CACHE_MAX_ENTRIES,
        "the cleared pool is the same bounded table"
    );

    image_cache_put_into(
        &mut cache,
        a_cache_key_for("fresh.png"),
        a_frame_of(100),
        usize::MAX,
    );
    assert_eq!(held_by_a_cache(&cache), vec!["fresh.png"]);
}

/// The away flush gives the video's probed geometry and its stream facts back together: the
/// caption's facts and the layout's geometry are two halves of one probe.
#[test]
fn the_away_flush_clears_the_video_geometry_and_stream_facts_together() {
    let path = PathBuf::from("films/clip.mkv");
    let key = VideoGeometryKey {
        path: path.clone(),
        version: file_version(&path),
    };
    VIDEO_STREAM_FACTS.lock().expect("stream facts").insert(
        key.clone(),
        VideoStreamFacts {
            codec: Some("h264".to_string()),
            fps: Some(30.0),
        },
    );
    video_geometry_cache().insert(key.clone(), ProbedGeometry::Unmeasurable);

    clear_video_geometry_cache();

    assert!(
        VIDEO_STREAM_FACTS
            .lock()
            .expect("stream facts")
            .get(&key)
            .is_none(),
        "the stream facts are given back beside the geometry"
    );
    assert!(
        video_geometry_cache().get(&key).is_none(),
        "and the probed geometry is given back"
    );
}

/// The away flush gives the default app names back: the next caption asks the Shell again rather
/// than answering from a table filled by a sweep.
#[test]
fn the_away_flush_gives_the_default_app_names_back() {
    APP_NAMES
        .lock()
        .expect("app names")
        .insert(".docx".to_string(), "Word".to_string());

    clear_app_names();

    assert!(
        APP_NAMES.lock().expect("app names").is_empty(),
        "the default app names are given back"
    );
}

/// A loop with nothing on screen does not wake for a caption that is not there, and one with a
/// caption that is does not wait as long.
///
/// The four bands and what each is for, in one list, because the numbers were tuned twice by
/// two commits that disagreed with each other and there was nowhere to ask whether a change
/// had broken the band next to it. The ordering is the claim: each band is strictly longer
/// than the one before it except where the caption says it should not be, and a band that
/// moved past its neighbour without anybody noticing is exactly what two tunings disagree
/// about looks like from the outside.
///
/// Nothing on screen is the slowest band and it ignores the other two entirely: there is no
/// picture to advance and no button to press, so the only thing the interval bounds is how
/// long a window message waits to be noticed.
#[test]
fn the_loop_s_own_cadence_is_the_slowest_thing_it_does() {
    assert_eq!(
        wait_before_the_next_tick(true, false, false),
        IDLE_WAIT_MS,
        "nothing on screen waits the longest, and is not a function of whether a pin is up"
    );
    assert_eq!(
        wait_before_the_next_tick(true, true, true),
        IDLE_WAIT_MS,
        "a pin and a wait do not make an idle loop turn: there is nothing to draw either"
    );

    assert_eq!(
        wait_before_the_next_tick(false, true, false),
        FRAME_WAIT_MS,
        "something moving turns at the frame rate, whatever is behind it"
    );
    assert_eq!(
        wait_before_the_next_tick(false, true, true),
        FRAME_WAIT_MS,
        "and a pin does not slow that down — a pinned video is still a video"
    );

    assert!(
        wait_before_the_next_tick(false, false, true)
            < wait_before_the_next_tick(false, false, false),
        "a pin's static tick is shorter than a hover's, because a pin's caption carries the \
             buttons that close it and a static preview's carries nothing: {} against {}",
        wait_before_the_next_tick(false, false, true),
        wait_before_the_next_tick(false, false, false)
    );
    assert!(
        wait_before_the_next_tick(false, false, false) < IDLE_WAIT_MS,
        "and anything on screen is more work than nothing on screen"
    );
}

/// A pinned window nothing is asking anything of sleeps until a message or a wake, rather than
/// keeping the short pinned cadence that makes a hand's chrome and hover instant.
///
/// The short cadence is what a pin with the pointer near it, a strip or a button hovered, a panel or
/// a tooltip or a menu up, a caret blinking or a question pending keeps; an idle picture pin has none
/// of those, and ten detached windows left standing were twenty wakeups a second each for nothing.
#[test]
fn an_idle_pin_sleeps_until_something_asks_it() {
    let pinned_cadence = wait_before_the_next_tick(false, false, true);
    assert_eq!(pinned_cadence, STATIC_PIN_WAIT_MS);

    assert_eq!(
        the_wait_a_tick_takes(pinned_cadence, false, true, false, false),
        STATIC_PIN_IDLE_WAIT_MS,
        "a pin with nothing asked of it sleeps for the idle ceiling"
    );
    assert_eq!(
        the_wait_a_tick_takes(pinned_cadence, false, true, false, true),
        pinned_cadence,
        "a pin the pointer or a clock is asking about keeps the short cadence"
    );
    assert_eq!(
        the_wait_a_tick_takes(pinned_cadence, false, true, true, false),
        pinned_cadence,
        "and so does one with a question pending on another thread"
    );
    assert_eq!(
        the_wait_a_tick_takes(FRAME_WAIT_MS, true, true, false, false),
        FRAME_WAIT_MS,
        "something moving keeps the frame cadence it was handed"
    );
    assert_eq!(
        the_wait_a_tick_takes(STATIC_WAIT_MS, false, false, false, false),
        STATIC_WAIT_MS,
        "a hover's own wait is not a pin's to change"
    );
    const {
        assert!(
            STATIC_PIN_IDLE_WAIT_MS < 3000,
            "the idle ceiling is under the Explorer hook's three-second stall bound"
        )
    };
}

/// A static tick skips the media lock, and the four things that stop it are each a way the
/// hint can be wrong.
///
/// The backstop is the one that matters and the one that costs. It exists because a file's
/// kind can change without a swap — streaming frames land after the fact, and this app
/// discovers a stream is a video by looking at it — and without it those frames are noticed
/// on the next swap rather than within half a second: a preview that stays a spinner over a
/// stream that is already playing. It is also the arm most likely to be argued away as a
/// cost on a machine where nothing streams, which is why it is a named argument rather than
/// a bare `elapsed()` four hundred lines from where it is decided.
#[test]
fn a_static_tick_looks_at_the_media_only_when_the_hint_cannot_be_trusted() {
    let just_looked = Duration::ZERO;
    let long_untouched = Duration::from_millis(STATIC_MEDIA_REFRESH_MS);

    assert!(
        !needs_a_full_media_look(false, false, false, just_looked),
        "a static tick that just looked, with nothing new and nothing waited for, looks again \
             not at all — this is the arm that made the loop cheap enough to leave running"
    );

    for (dynamic, a_wait, generation_moved, what) in [
        (true, false, false, "the hint says something moved"),
        (
            false,
            true,
            false,
            "a load, a walk or a player is outstanding",
        ),
        (false, false, true, "a swap has installed a different hover"),
    ] {
        assert!(
            needs_a_full_media_look(dynamic, a_wait, generation_moved, just_looked),
            "{what}, so the hint is not worth trusting this tick"
        );
    }

    // And the backstop, which is the only arm that fires with nothing new at all.
    assert!(
        needs_a_full_media_look(false, false, false, long_untouched),
        "and after half a second of nothing the media is looked at anyway, so a kind that \
             changed without a swap — a stream that turned out to be a video — is noticed within \
             half a second rather than on the next hover"
    );
}

/// A pin's video keeps the place at the top and a hover's does not, because a hover's
/// competes with nothing and re-asserting topmost for a tooltip is five DWM reorders a
/// second spent on a window that was in front when nobody clicked anything.
#[test]
fn only_a_pinned_players_window_is_put_back_in_front_often() {
    assert_eq!(topmost_cadence_ms(true), PIN_TOPMOST_REASSERT_MS);
    assert_eq!(topmost_cadence_ms(false), HOVER_TOPMOST_REASSERT_MS);
    assert!(
        topmost_cadence_ms(true) < topmost_cadence_ms(false),
        "a pin competes with the pin's own window for the top and so keeps the tighter band"
    );
}

/// the floor an animation frame's own delay is lifted to, and which /// frames it is lifted for.
#[test]
fn an_animation_floor_holds_back_nothing_a_file_itself_timed() {
    // A frame's delay as the APNG decoder hands it over: milliseconds, kept as the
    // exact ratio the file wrote so that a hundredth of a second is not lost to
    // integer division before the floor ever sees it.
    let frame_of = |numerator: u32, denominator: u32| {
        image::Frame::from_parts(
            image::RgbaImage::new(1, 1),
            0,
            0,
            image::Delay::from_numer_denom_ms(numerator, denominator),
        )
    };

    assert_eq!(
        apng_frame_delay_ms(&frame_of(50, 3)),
        16,
        "a frame timed at sixty a second — sixteen and two thirds milliseconds, which is \
             what a hundredth of a second a frame is written as — is played at the file's own \
             sixty and not held to thirty"
    );
    assert_eq!(
        apng_frame_delay_ms(&frame_of(33, 1)),
        33,
        "and a file slower than the floor keeps the delay it was authored at"
    );
    assert_eq!(
        apng_frame_delay_ms(&frame_of(0, 1)),
        16,
        "while a file saying nothing at all is lifted to the floor rather than spun as \
             fast as the message pump allows"
    );
    assert_eq!(
        SPINNER_TURN_MS, 33,
        "and the two floors stay apart: an arc turns at thirty because it is a mark, and \
             a mark is not a picture to be run at a picture's speed"
    );
}

/// A travel's frames are paced by the compositor, and the two ways that does not happen are both
/// refusals to pace them rather than fallbacks *into* the compositor: a flush that could not be made
/// at all, and one that came back before anything was drawn.
///
/// The second is the one worth writing down. A flush that returns at once is a compositor with
/// nothing to draw, and a loop that read it as a frame rate would turn at the speed of an empty call
/// — a spin rather than a cadence — where the loop's own wait is what it had before any of this (see
/// `wait_for_the_compositor`).
#[test]
fn a_compositor_frame_is_only_the_pace_of_a_tick_that_was_drawn() {
    assert!(
        compositor_paced_the_tick(true, COMPOSITOR_FRAME_FLOOR),
        "a flush that waited a millisecond of a floor is a tick that was paced"
    );
    assert!(
        compositor_paced_the_tick(true, Duration::from_millis(7)),
        "and so is the period of a 144 Hz display's frame"
    );
    assert!(
        !compositor_paced_the_tick(true, Duration::from_micros(100)),
        "a flush that came back at once is not a frame rate: the tick keeps its own wait"
    );
    assert!(
        !compositor_paced_the_tick(false, Duration::from_millis(7)),
        "and a compositor that cannot be asked at all is the same answer"
    );
    assert!(
        COMPOSITOR_FRAME_FLOOR < Duration::from_millis(7),
        "the floor is under any display's period, so a frame a display drew is never refused"
    );
}

/// **A frame loaded for a settled zoom is answered but not stored.** While the larger frame is on
/// screen every smaller zoom box is already covered by it (`box_is_covered`), so a zoom-in walk's
/// intermediate frames are dead weight in the shared 128 MB cache; `remember = false` is what the
/// zoom relayout passes. The same load with `remember = true` is cached exactly as a hover's is.
#[test]
fn a_load_that_does_not_remember_is_answered_without_filling_the_frame_cache() {
    clear_image_cache();
    let folder = std::env::temp_dir().join(format!(
        "rust-hover-preview-zoom-remember-{}",
        std::process::id()
    ));
    let _ = std::fs::create_dir_all(&folder);
    let path = folder.join("picture.png");
    let picture = image::RgbImage::from_fn(48, 32, |x, y| {
        image::Rgb([(x * 5) as u8, (y * 7) as u8, ((x + y) * 3) as u8])
    });
    picture.save(&path).expect("a temporary picture");

    let pathbuf = path.clone();
    let media = load_static_image(&pathbuf, 24, 16, PreviewScale::Percent(100), false)
        .expect("the frame is still answered");
    assert_eq!((media.current_width(), media.current_height()), (24, 16));
    assert_eq!(
        IMAGE_CACHE.lock().unwrap().entries.len(),
        0,
        "a zoom's settled frame is not remembered in the shared hover cache"
    );
    drop(media);

    let media = load_static_image(&pathbuf, 24, 16, PreviewScale::Percent(100), true)
        .expect("the same load remembered");
    assert_eq!((media.current_width(), media.current_height()), (24, 16));
    assert_eq!(
        IMAGE_CACHE.lock().unwrap().entries.len(),
        1,
        "while a hover, take-up or box-change load still fills the cache"
    );

    drop(media);
    clear_image_cache();
    let _ = std::fs::remove_dir_all(&folder);
}
