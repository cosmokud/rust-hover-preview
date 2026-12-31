use super::*;

/// A 1x1 `ImageFrame` whose pixel buffer is `bytes` bytes long (charged by
/// `image_cache_entry_bytes` via `pixels.len()`).
fn a_frame_of(bytes: usize) -> Arc<ImageFrame> {
    Arc::new(ImageFrame::new(vec![0u8; bytes], 1, 1, 0))
}

/// A synthetic `ImageCacheKey` named `name`: missing-file version `(None, 0)` (the `file_version`
/// fallback in `src/ui/preview_window/image_cache.rs`), box 1x1, metadata pixel-key 0.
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

/// Byte charge `image_cache_entry_bytes` assigns one frame and its key: pixels + path bytes +
/// `ImageCacheKey`/`ImageCacheEntry` struct sizes + `IMAGE_CACHE_BUCKET_OVERHEAD`. UNIT: bytes.
fn a_cache_cost(name: &str, pixels: usize) -> usize {
    image_cache_entry_bytes(&a_cache_key_for(name), &a_frame_of(pixels))
}

/// A test-owned `ImageCache` with one frame per `(name, bytes)` entry, inserted in slice order so
/// the first is LRU and the last is MRU (each put uses limit `usize::MAX`, so nothing trims).
///
/// Own cache rather than `IMAGE_CACHE`: `image_cache_trim`/`image_cache_put_into` take cache and
/// limit as arguments; the live budget comes from `image_cache_limit_bytes` per call, so a tray
/// edit applies without a restart.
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

/// File names the cache still holds, LRU first.
///
/// WHY the reversal: `BoundedCache::iter_mru` yields MRU -> LRU, and eviction order *is* the
/// policy under test; hash-map iteration order would let a different eviction rule pass.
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

/// INVARIANT (eviction policy): the least-recently-used frame is dropped first, whatever the
/// sizes; kept frames survive in LRU -> MRU order. Budget is bytes (`image_cache_limit_bytes`),
/// not entries.
///
/// WHY not largest-first: a 4K frame (~33 MB) would be evicted by a 32-pixel icon, so the preview
/// the user just hovered is re-decoded on every return. WHY not insertion order: a frame being
/// looked at now would give way to one nobody asked for since first hover. Bytes match the
/// resource that runs out (memory): a display-sized frame is ~33 MB against a few KB for an icon.
#[test]
fn the_frame_least_recently_used_is_the_one_dropped() {
    let mut cache = a_cache_of(&[
        ("oldest.png", 4_000),
        ("middle.png", 100),
        ("newest.png", 4_000),
    ]);

    // With 5,000 bytes only the 100-byte middle frame plus one 4,000-byte frame fit, so a
    // largest-first rule could drop the newest; LRU drops `oldest.png`.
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

/// CONTRACT: limit 0 empties the cache; a limit the cache already fits inside drops nothing.
///
/// WHY the empty-cache break: `image_cache_trim` loops `while cache.bytes > limit` calling
/// `pop_lru()`; on an empty cache that returns `None` and the loop breaks rather than spinning
/// with the budget unmet (`image_cache_mb = 0` means hold nothing).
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

    // Other direction: a budget the cache already fits inside drops nothing.
    let mut cache = a_cache_of(&[("a.png", 100)]);
    image_cache_trim(&mut cache, 1_000_000);
    assert_eq!(held_by_a_cache(&cache), vec!["a.png"]);
    assert_eq!(cache.bytes, a_cache_cost("a.png", 100));
}

/// CONTRACT: `image_cache_trim` evicts whole LRU frames until `cache.bytes <= limit`; a budget
/// between two frame costs is under-shot by whole frames, never filled by evicting one more.
///
/// WHY: the extra frame would free tens of megabytes the budget never asked for.
#[test]
fn the_budget_is_hit_by_whole_frames_and_no_further() {
    let mut cache = a_cache_of(&[("a.png", 1_000), ("b.png", 1_000), ("c.png", 1_000)]);

    // Budget 2,500 fits two of the three frames: exactly one eviction.
    image_cache_trim(&mut cache, 2_500);
    assert_eq!(held_by_a_cache(&cache), vec!["b.png", "c.png"]);

    // Budget 1,500 fits one frame but not two: one eviction, and a second would free another
    // frame (1,000 pixel bytes) the budget did not ask for.
    image_cache_trim(&mut cache, 1_500);
    assert_eq!(held_by_a_cache(&cache), vec!["c.png"]);
    assert_eq!(cache.bytes, a_cache_cost("c.png", 1_000));
}

/// INVARIANT: the entry ceiling (`IMAGE_CACHE_MAX_ENTRIES` = 2048) bounds the table beside the
/// byte budget; at the ceiling a new key evicts the LRU frame and subtracts its bytes. A sweep of
/// thousands of tiny pictures must not grow keys/buckets without bound even when total pixels are
/// small.
#[test]
fn the_entry_ceiling_holds_the_cache_to_2048_frames() {
    let mut cache = ImageCache::default();
    let over = IMAGE_CACHE_MAX_ENTRIES + 5;

    // GOTCHA: `BoundedCache::insert` evicts at capacity without returning the dropped entry, so
    // `image_cache_put_into` pre-evicts with `pop_lru` to subtract its bytes; `cache.bytes` must
    // equal the sum of held `ImageCacheEntry::bytes` (`src/ui/preview_window/image_cache.rs`).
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

/// CONTRACT: `image_cache_entry_bytes` charges pixels + key path bytes + `ImageCacheKey` and
/// `ImageCacheEntry` struct sizes + `IMAGE_CACHE_BUCKET_OVERHEAD` (64-byte flat table-slot
/// allowance); `ImageCache::bytes` accumulates the same charge per entry. UNIT: bytes.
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

/// CONTRACT: `image_cache_get_from` trims to the limit, then `BoundedCache::get` promotes the hit
/// to MRU; eviction (`pop_lru`) unlinks the LRU tail in O(1) via index + LRU links, no scan or
/// key clone.
#[test]
fn a_hit_makes_a_frame_the_most_recent_and_the_oldest_is_evicted() {
    let mut cache = a_cache_of(&[("a.png", 1_000), ("b.png", 1_000), ("c.png", 1_000)]);

    assert!(
        image_cache_get_from(&mut cache, &a_cache_key_for("a.png"), usize::MAX).is_some(),
        "the oldest frame is still held"
    );

    // Budget 2,500 fits two entries; `a.png` was just touched (MRU), so `b.png` is now LRU.
    image_cache_trim(&mut cache, 2_500);
    assert_eq!(
        held_by_a_cache(&cache),
        vec!["c.png", "a.png"],
        "the hit frame survives and the frame between the two is evicted"
    );
}

/// CONTRACT: `image_cache_clear` empties the table, resets `bytes` to 0, keeps the configured
/// ceiling (`BoundedCache::capacity() == IMAGE_CACHE_MAX_ENTRIES`) and leaves the cache reusable.
/// GOTCHA: `BoundedCache::clear` shrinks the index/entry/free Vecs; `capacity()` returns the
/// configured ceiling, not Vec capacity (`src/cache.rs::BoundedCache`).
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

/// `clear_video_geometry_cache` (away flush: `src/app/away_flush.rs::flush_the_caches`) clears
/// `VIDEO_GEOMETRY_CACHE` and `VIDEO_STREAM_FACTS` together: layout geometry and caption facts are
/// two halves of one probe and go back together so the next hover re-probes both.
/// XREF: `src/ui/preview_window/media_data.rs::clear_video_geometry_cache`.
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

/// `clear_app_names` (away flush via `src/ui/preview_window.rs::flush_the_memory_caches`) empties
/// `APP_NAMES`, so the next `default_app_name` asks the Shell again instead of answering from the
/// flushed table.
/// XREF: `src/ui/preview_window/pin_model.rs::{APP_NAMES, clear_app_names, default_app_name}`.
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

/// ORDER of `wait_before_the_next_tick` bands: `FRAME_WAIT_MS` (16) < `STATIC_PIN_WAIT_MS` (50) <
/// `STATIC_WAIT_MS` (150) < `IDLE_WAIT_MS` (1500).
///
/// The ordering is the contract: `nothing_on_screen` wins over `dynamic` and `pinned` (idle ignores
/// both), `dynamic` wins over `pinned` (a pinned video still runs at frame cadence), and only the
/// static band splits on the pin (a pin's caption carries buttons; a static hover's carries
/// nothing). XREF: `src/ui/preview_window/tick.rs::wait_before_the_next_tick`.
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

/// CONTRACT: `the_wait_a_tick_takes` returns `wait_ms.max(STATIC_PIN_IDLE_WAIT_MS)` (1500) when
/// `!moving && pinned && !pending && !asks_the_pointer`, else `wait_ms` unchanged.
///
/// WHY: an idle picture pin otherwise wakes every `STATIC_PIN_WAIT_MS` (50 ms = 20/s) for nothing.
/// Asking conditions (`the_pin_asks_the_pointer`): keyboard claim without focus, open find bar,
/// blinking caret, playlist search focus, pointer near the pin, pin chrome/drag/tooltip/menu state.
/// `pending` = answer awaited from another thread or engine folder.
/// XREF: `src/ui/preview_window/tick.rs::the_wait_a_tick_takes`,
/// `src/ui/preview_window/pin_chrome_layout.rs::the_pin_asks_the_pointer`.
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
    // 3000 = `src/shell/explorer_hook/view_sort.rs::PREVIEW_STALL_MS`.
    const {
        assert!(
            STATIC_PIN_IDLE_WAIT_MS < 3000,
            "the idle ceiling is under the Explorer hook's three-second stall bound"
        )
    };
}

/// CONTRACT: `needs_a_full_media_look` forces a full media look (locks `CURRENT_MEDIA`) on any of
/// `dynamic_hint`, `a_wait` (outstanding load/walk/player), `generation_moved` (a swap installed a
/// new hover), or `since_the_last_one >= STATIC_MEDIA_REFRESH_MS` (500 ms backstop); otherwise a
/// static tick skips the lock.
///
/// WHY the backstop: a file's kind can change without a swap (streaming frames land late; a stream
/// is recognised as video by looking), and without it those frames show only on the next swap — a
/// spinner over an already-playing stream. Keep it as a named argument, not a bare `elapsed()`.
/// XREF: `src/ui/preview_window/tick.rs::needs_a_full_media_look`.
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

    // Backstop: the only arm that fires with nothing new.
    assert!(
        needs_a_full_media_look(false, false, false, long_untouched),
        "and after half a second of nothing the media is looked at anyway, so a kind that \
             changed without a swap — a stream that turned out to be a video — is noticed within \
             half a second rather than on the next hover"
    );
}

/// CONTRACT: player topmost re-assert cadence is `PIN_TOPMOST_REASSERT_MS` (200 ms) when pinned and
/// `HOVER_TOPMOST_REASSERT_MS` (1000 ms) on a hover.
///
/// WHY: a pinned player competes with the pin's own window for the top band; a hover player
/// competes with nothing, and the pin's 5/s cadence would be needless DWM reorders for a tooltip.
/// XREF: `src/ui/preview_window/tick.rs::topmost_cadence_ms`.
#[test]
fn only_a_pinned_players_window_is_put_back_in_front_often() {
    assert_eq!(topmost_cadence_ms(true), PIN_TOPMOST_REASSERT_MS);
    assert_eq!(topmost_cadence_ms(false), HOVER_TOPMOST_REASSERT_MS);
    assert!(
        topmost_cadence_ms(true) < topmost_cadence_ms(false),
        "a pin competes with the pin's own window for the top and so keeps the tighter band"
    );
}

/// CONTRACT: `apng_frame_delay_ms` truncates the file's `numer_denom_ms` ratio to whole ms and
/// floors it at `MIN_ANIMATION_FRAME_DELAY_MS` (16 ms); a slower authored delay is kept, a zero
/// delay or zero denominator is lifted to the floor. UNIT: ms.
#[test]
fn an_animation_floor_holds_back_nothing_a_file_itself_timed() {
    // `Delay::from_numer_denom_ms`: numerator/denominator in ms, the exact ratio `numer_denom_ms`
    // hands over; integer division and the floor happen in `apng_frame_delay_ms`.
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

/// CONTRACT: `compositor_paced_the_tick(flushed, took)` is true only when `DwmFlush` succeeded AND
/// `took >= COMPOSITOR_FRAME_FLOOR` (1 ms); otherwise the caller falls back to the loop's own
/// `wait_preview_channel(rx, wait_ms)`.
///
/// WHY the floor: a flush returning at once is a compositor with nothing drawn; reading it as a
/// frame period would turn the loop at the speed of an empty call (a spin) instead of a cadence.
/// XREF: `src/ui/preview_window/tick.rs::{compositor_paced_the_tick, wait_for_the_compositor,
/// COMPOSITOR_FRAME_FLOOR}` (pacing for wheel-zoom travel and picture pan).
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

/// CONTRACT: `load_static_image(..., remember = false)` answers the frame but stores nothing in
/// `IMAGE_CACHE`; `remember = true` stores it as a hover does (cache lookup runs on both roads).
///
/// WHY: a settled `PinRelayoutRoad::Zoom` frame is decoded at the zoom box while the held larger
/// frame already covers smaller boxes (`box_is_covered`), so zoom-in intermediate frames are dead
/// weight in the shared cache (default `DEFAULT_IMAGE_CACHE_MB` = 128 MB). The zoom relayout passes
/// `remember = false` (`!matches!(road, PinRelayoutRoad::Zoom)`).
/// XREF: `src/ui/preview_window/load.rs::load_static_image`,
/// `src/ui/preview_window/pin_install.rs::{relayout_pinned_media, box_is_covered}`,
/// `src/ui/preview_window/event_loop.rs::run_preview_window` (hover passes `remember = true`).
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
