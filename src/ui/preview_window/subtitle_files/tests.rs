use super::*;

/// `extraction_args`: each track with a drawable small form (`extension`: `ass`/`ssa` -> `ass`, `subrip`/`text`/`mov_text` -> `srt`) gets `-map 0:s:<index> -c:s copy <folder>/sub<index>.<ext>`.
/// Codecs with no small form (`dvd_subtitle`, `hdmv_pgs_subtitle`) get no output; their original indices stay in the numbering (`sub<i>` uses the subtitle-relative stream index, not a count of written files). No copyable track -> `None`.
#[test]
fn the_one_pass_copies_every_track_that_has_a_small_form() {
    let folder = Path::new("cache");
    let film = Path::new("film.mkv");
    let codecs = [
        "ass".to_string(),
        "dvd_subtitle".to_string(),
        "subrip".to_string(),
        "hdmv_pgs_subtitle".to_string(),
    ];

    let args =
        extraction_args(folder, film, &codecs, &[]).expect("two copyable tracks make a command");

    assert_eq!(
        &args[..6],
        ["-y", "-v", "error", "-hide_banner", "-i", "film.mkv"],
        "the pass is quiet and the film is its input: {args:?}"
    );

    // `dvd_subtitle` (index 1) has no small form and PGS (index 3) is refused by the `subtitles`
    // filter, so neither is mapped; indices 0 (`ass`) and 2 (`subrip`) keep their own numbers —
    // why names carry the track's stream index, not a written-file count.
    for (index, extension) in [(0usize, "ass"), (2, "srt")] {
        let position = args
            .iter()
            .position(|argument| argument == &format!("0:s:{index}"))
            .expect("every copyable track has its own map");

        assert_eq!(
            args[position - 1],
            "-map",
            "the map names a stream: {args:?}"
        );
        assert_eq!(
            args[position + 1],
            "-c:s",
            "and the stream is copied: {args:?}"
        );
        assert_eq!(
            args[position + 2],
            "copy",
            "copied, not converted: {args:?}"
        );
        assert_eq!(
            Path::new(&args[position + 3]),
            folder.join(format!("sub{index}.{extension}")),
            "the output is the file the reader looks for, so the extension has to be the codec's \
             own: {args:?}"
        );
    }

    for index in [1usize, 3] {
        assert!(
            !args.iter().any(|argument| argument
                .contains(&format!("sub{index}."))
                || argument == &format!("0:s:{index}")),
            "the track with no drawable small form is left out rather than written as something it \
             is not — a PGS copy above all, which the filter refuses and takes the picture with it: \
             {args:?}"
        );
    }

    // No copyable track -> `extraction_args` returns `None` (`tracks.is_empty()`): the pass would read
    // the whole film and write nothing, which the caller must never start.
    assert_eq!(
        extraction_args(folder, film, &["dvd_subtitle".to_string()], &[]),
        None,
        "a read that produces nothing is the one thing the caller must never start"
    );
    assert_eq!(
        extraction_args(folder, film, &["hdmv_pgs_subtitle".to_string()], &[]),
        None,
        "and a PGS-only film is the same nothing: a copy of a track the filter refuses is a copy \
         that would take the film's picture down with it"
    );
}

/// `resolve` ignores a stale `sup` copy an older build left in a film folder (`drawable_copy` accepts only `ass`/`ssa`/`srt`), while drawable copies beside it still answer.
///
/// The name filter is the repair for a cache a previous build poisoned: derived files are read by every later probe (geometry cache in memory, folder on disk), so ignoring the stale file lets the film preview again without clearing anything.
///
/// `VideoSubtitlesSetting::stood_at(true)`: the resolver's normal answer with `video_subtitles` on (`resolve` returns `None` when `subtitles_wanted()` is false).
#[test]
fn a_stale_pgs_copy_is_not_read_back_as_an_answer() {
    let _setting = VideoSubtitlesSetting::stood_at(true);
    let dir = std::env::temp_dir().join(format!("subtitle-sup-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let film = dir.join("episode.mkv");
    std::fs::write(&film, b"stand-in").expect("a stand-in film is writable");

    let folder = film_folder(&film);
    std::fs::create_dir_all(&folder).expect("the film's own folder is creatable");
    std::fs::write(folder.join("sub0.sup"), b"stand-in").expect("a stand-in copy is writable");

    assert!(
        resolve(&film, &["hdmv_pgs_subtitle".to_string()]).is_none(),
        "a folder holding only a copy the filter cannot draw holds nothing this app may name"
    );

    // With a drawable copy beside the stale `sup`, the folder still needs the pass's `finished`
    // marker (`FINISHED_MARKER`): before it, `resolve` is `None`; after it, `sub1.ass` is track 1
    // and the `sup` is still ignored.
    let ass = folder.join("sub1.ass");
    std::fs::write(&ass, b"[Script Info]\n").expect("a stand-in copy is writable");
    assert!(
        resolve(&film, &["hdmv_pgs_subtitle".to_string(), "ass".to_string()]).is_none(),
        "a folder with no mark behind it is not an answer, whatever a build left in it"
    );

    std::fs::write(folder.join(FINISHED_MARKER), b"").expect("the pass's own mark is writable");
    let derived = resolve(&film, &["hdmv_pgs_subtitle".to_string(), "ass".to_string()])
        .expect("a drawable copy means an answer");

    assert_eq!(
        derived.track(0),
        None,
        "the PGS track's slot stays a hole, whatever a folder from an older build holds"
    );
    assert_eq!(
        derived.track(1),
        Some(ass.as_path()),
        "while its neighbour is answered under its own number"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// `extraction_args` dumps only font attachments (`font_codec`: `ttf`/`otf`), each as args `-dump_attachment:t:<attachment_index>` `font<index>.ttf`, keeping the container's attachment-stream indices; non-font attachments (e.g. a cover `mjpeg` at index 0) are skipped.
#[test]
fn the_one_pass_dumps_the_containers_fonts_and_nothing_else() {
    let folder = Path::new("cache");
    let film = Path::new("film.mkv");
    let codecs = ["ass".to_string()];
    let attachments = ["mjpeg".to_string(), "ttf".to_string(), "otf".to_string()];

    let args = extraction_args(folder, film, &codecs, &attachments)
        .expect("a copyable track makes a command");

    for (index, name) in [(1usize, "font1.ttf"), (2, "font2.ttf")] {
        let position = args
            .iter()
            .position(|argument| argument == &format!("-dump_attachment:t:{index}"))
            .expect("every font is dumped");

        assert_eq!(
            args[position + 1],
            name,
            "under its own relative name, because an absolute one is refused outright by FFmpeg \
             9.0.2 — measured, `Filename ... is unsafe` — and the subtitle files are not written \
             either when it is: {args:?}"
        );
    }

    assert!(
        !args.iter().any(|argument| argument.contains("font0")),
        "the first attachment is a cover image, and `fontsdir` would never read it: {args:?}"
    );
}

/// `extraction_due` contract: true only when `sidecar.is_none() && derived.is_none() && subtitle_streams > 0 && codecs.iter().any(|codec| extension(codec).is_some())`.
#[test]
fn an_extraction_is_due_only_for_a_film_that_has_something_to_copy_and_nowhere_to_read_it() {
    let copyable = ["ass".to_string()];
    let uncopyable = ["dvd_subtitle".to_string()];
    let copied = DerivedSubtitles {
        tracks: vec![Some(PathBuf::from("sub0.ass"))],
        fonts: None,
    };

    assert!(
        extraction_due(None, None, 1, &copyable),
        "an embedded track with no sidecar and nothing copied yet is the case this exists for"
    );
    assert!(
        !extraction_due(Some(Path::new("episode.srt")), None, 1, &copyable),
        "a sidecar beside the film is already a small file to draw"
    );
    assert!(
        !extraction_due(None, Some(&copied), 1, &copyable),
        "files already copied are the answer itself"
    );
    assert!(
        !extraction_due(None, None, 0, &copyable),
        "a film with no subtitle streams has nothing to copy"
    );
    assert!(
        !extraction_due(None, None, 1, &uncopyable),
        "a film whose only track has no small form would be a whole read producing nothing"
    );
}

/// `resolve` reads the folder's `sub<i>.<ext>` names back into `DerivedSubtitles::tracks` by subtitle-relative index (holes stay `None` for tracks with no small form), and requires the `finished` marker plus at least one usable copy; `None` otherwise.
///
/// `fonts` is `Some(<folder>/fonts)` only when that folder holds a file (`holds_files`), else `None`; the test walks `None` before any copy/marker, holes vs filled slot, empty fonts folder vs `font0.ttf`.
///
/// `VideoSubtitlesSetting::stood_at(true)`: resolver's normal answer with `video_subtitles` on (`resolve` returns `None` when off).
#[test]
fn what_is_already_in_the_folder_is_answered_by_track_with_its_fonts() {
    let _setting = VideoSubtitlesSetting::stood_at(true);
    let dir = std::env::temp_dir().join(format!("subtitle-files-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let film = dir.join("episode.mkv");
    std::fs::write(&film, b"stand-in").expect("a stand-in film is writable");

    assert!(
        resolve(&film, &["ass".to_string()]).is_none(),
        "nothing written yet is the answer the spawning hover needs"
    );

    let folder = film_folder(&film);
    std::fs::create_dir_all(&folder).expect("the film's own folder is creatable");
    std::fs::create_dir_all(folder.join(FONTS_FOLDER)).expect("its fonts folder is creatable");
    let copy = folder.join("sub1.ass");
    std::fs::write(&copy, b"[Script Info]\n").expect("a stand-in copy is writable");

    // Track 0's codec (`dvd_subtitle`) has no small form, so only track 1 is on disk (`sub1.ass`):
    // the film's first subtitle track is a hole and its neighbour answers at index 1.
    let codecs = ["dvd_subtitle".to_string(), "ass".to_string()];

    assert!(
        resolve(&film, &codecs).is_none(),
        "a copy is read back only through the pass's own mark, so a folder that does not carry it \
         is not an answer however its files are named"
    );

    std::fs::write(folder.join(FINISHED_MARKER), b"").expect("the pass's own mark is writable");
    let derived = resolve(&film, &codecs).expect("a copy means an answer");

    assert_eq!(
        derived.track(0),
        None,
        "a track whose codec has no small form has no file, and its place is a hole rather than \
         its neighbour's answer"
    );
    assert_eq!(
        derived.track(1),
        Some(copy.as_path()),
        "and the copied track is answered under its own number"
    );
    assert_eq!(
        derived.fonts, None,
        "a fonts folder that holds nothing is not named"
    );

    std::fs::write(folder.join(FONTS_FOLDER).join("font0.ttf"), b"stand-in")
        .expect("a stand-in font is writable");
    let derived = resolve(&film, &codecs).expect("a copy means an answer");
    assert_eq!(
        derived.fonts.as_deref(),
        Some(folder.join(FONTS_FOLDER).as_path()),
        "a fonts folder that holds a face is named with the track"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// `resolve` requires `<key>/finished`; a folder holding `sub0.ass` without the marker is `None`, with it is `Some(track(0) = sub0.ass)`.
///
/// WHY: copies are read back by name, so a folder from a pass cut short — or from an older build whose failure path left outputs open — would be named to the `subtitles` filter and fail filtergraph construction. `spawn_subtitle_extraction` writes the marker after `copy_out` returns true.
///
/// `VideoSubtitlesSetting::stood_at(true)`: resolver's normal answer with `video_subtitles` on (`resolve` returns `None` when off).
#[test]
fn a_folder_is_an_answer_only_where_the_pass_said_it_finished() {
    let _setting = VideoSubtitlesSetting::stood_at(true);
    let dir = std::env::temp_dir().join(format!("subtitle-finished-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let film = dir.join("episode.mkv");
    std::fs::write(&film, b"stand-in").expect("a stand-in film is writable");

    let folder = film_folder(&film);
    std::fs::create_dir_all(&folder).expect("the film's own folder is creatable");
    let copy = folder.join("sub0.ass");
    std::fs::write(&copy, b"[Script Info]\n").expect("a stand-in copy is writable");

    assert!(
        resolve(&film, &["ass".to_string()]).is_none(),
        "a folder with no mark behind it is not read: every folder the builds that had no mark \
         left is this shape, and it is the shape that kept a bad answer cached for good"
    );

    std::fs::write(folder.join(FINISHED_MARKER), b"").expect("the pass's own mark is writable");

    let derived =
        resolve(&film, &["ass".to_string()]).expect("a finished pass's copy is an answer");
    assert_eq!(
        derived.track(0),
        Some(copy.as_path()),
        "and it is answered by track as every copy is"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// `resolve` ignores zero-byte `sub<i>.<ext>` files even in a marked folder (`metadata.len() > 0`); a non-empty neighbour is still answered.
///
/// WHY: a failed pass with outputs open left zero-byte `sub<i>.<ext>` for every track (one 29-stream release had 29 empty `sub<i>.ass`); `resolve` answered with them and the `subtitles` filter, which cannot open an empty file, failed to build its graph and took the player down on every hover and pin. Belt beside brace: the marker is written only after `copy_out` succeeded, yet empty files must never answer.
///
/// `VideoSubtitlesSetting::stood_at(true)`: resolver's normal answer with `video_subtitles` on (`resolve` returns `None` when off).
#[test]
fn a_copy_with_no_bytes_is_not_an_answer() {
    let _setting = VideoSubtitlesSetting::stood_at(true);
    let dir = std::env::temp_dir().join(format!("subtitle-empty-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let film = dir.join("episode.mkv");
    std::fs::write(&film, b"stand-in").expect("a stand-in film is writable");

    let folder = film_folder(&film);
    std::fs::create_dir_all(&folder).expect("the film's own folder is creatable");
    std::fs::write(folder.join("sub0.ass"), b"").expect("a zero-byte stand-in is writable");
    std::fs::write(
        folder.join("sub1.srt"),
        b"1\n00:00:01,000 --> 00:00:02,000\nx\n",
    )
    .expect("a stand-in copy is writable");
    std::fs::write(folder.join(FINISHED_MARKER), b"").expect("the pass's own mark is writable");

    let derived = resolve(&film, &["ass".to_string(), "subrip".to_string()])
        .expect("the copy with bytes in it is still an answer");

    assert_eq!(
        derived.track(0),
        None,
        "a zero-byte file is not a copy: naming one to the filter is a filtergraph that fails to \
         build, which is the preview lost for good"
    );
    assert_eq!(
        derived.track(1),
        Some(folder.join("sub1.srt").as_path()),
        "while its neighbour with bytes in it is answered as it always was"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// `key` hashes the lowercased lossy path, file length, and mtime nanos (`src/ui/preview_window/subtitle_files.rs::key`), so replacing a film's bytes changes `<key>` and the old folder is not reused.
#[test]
fn the_name_of_a_films_folder_moves_when_the_film_does() {
    let dir = std::env::temp_dir().join(format!("subtitle-key-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let film = dir.join("episode.mkv");
    std::fs::write(&film, b"first").expect("a stand-in film is writable");
    let first = key(&film);

    std::fs::write(&film, b"a different length altogether").expect("the stand-in is rewritable");

    assert_ne!(
        first,
        key(&film),
        "a film whose bytes changed is a film whose subtitles are copied again"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// `Slot` single-flight state machine, exercised on a private `Slot` (not global `RUNNING`): `claim` reuses a running same-path pass (`None`), displaces any other film or a dropped pass (marks it `dropped`, returns it); `keep(Some(path))` drops a pass for another path, `keep(None)` drops the running pass; `release(&arc)` clears the slot only when it still holds that `Arc` (`Arc::ptr_eq`).
///
/// Test walks: empty slot; same-film `claim` -> `None`; second film displaces first (`dropped` true); `keep(Some(second))` keeps, `keep(Some(first))` drops; `claim(first)` displaces the dropped pass; `keep(None)` drops; stale `release(&one)`/`release(&two)` do not clear the current claim, `release(&four)` does.
#[test]
fn one_extraction_at_a_time_is_the_slot_the_newest_window_takes() {
    let first = Path::new("hl-slot-first.mkv");
    let second = Path::new("hl-slot-second.mkv");
    let mut slot = Slot::default();

    // Empty slot: `keep` (for a film or `None`) no-ops when nothing is running (`Slot::keep` returns early).
    slot.keep(None);
    slot.keep(Some(first));

    let (one, displaced) = slot.claim(first).expect("the empty slot is claimed");
    assert!(displaced.is_none(), "nothing was running to displace");
    assert!(
        slot.claim(first).is_none(),
        "a film already being copied is not copied again"
    );

    let (two, displaced) = slot.claim(second).expect("another film takes the slot");
    let displaced = displaced.expect("the task it displaced is answered with it");
    assert!(
        displaced.dropped.load(Ordering::Acquire),
        "and the displaced task is dropped: the film on screen is the one worth reading"
    );
    assert!(!two.dropped.load(Ordering::Acquire));

    // `keep(Some(second))` leaves `two` running; `keep(Some(first))` marks it `dropped`. Callers of
    // `keep_extraction_for`: `show_preview`/`show_preview_keyboard`/`pin_install` keep their film,
    // `hide_preview` (hover ended) and `end_pin` (pin down) keep `None`.
    slot.keep(Some(second));
    assert!(
        !two.dropped.load(Ordering::Acquire),
        "the window showing the film keeps its copy running"
    );
    slot.keep(Some(first));
    assert!(
        two.dropped.load(Ordering::Acquire),
        "a window showing another film drops it"
    );

    let (three, displaced) = slot
        .claim(first)
        .expect("a dropped task does not hold the slot");
    assert!(
        displaced.is_some_and(|displaced| Arc::ptr_eq(&displaced, &two)),
        "and the dropped task is what this one displaces"
    );

    slot.keep(None);
    assert!(
        three.dropped.load(Ordering::Acquire),
        "a preview that has gone asks for no copy at all"
    );

    // `release` checks identity: `one` and `two` are displaced tasks, so releasing them leaves `four`'s
    // claim standing; `release(&four)` clears the slot.
    let (four, _) = slot.claim(second).expect("the slot is free again");
    slot.release(&one);
    assert!(
        slot.claim(second).is_none(),
        "the ending first task left the fourth task's claim standing"
    );
    slot.release(&two);
    assert!(
        slot.claim(second).is_none(),
        "and the displaced second task left it standing as well"
    );
    slot.release(&four);
    assert!(
        slot.claim(second).is_some(),
        "while the task that actually owns it gives it up"
    );
}

/// `discard` removes `<key>/` whole (including `fonts/`); called before every pass and after a pass that failed/left nothing (`src/ui/preview_window/subtitle_files.rs::spawn_subtitle_extraction`). A half-written folder that a later `resolve` could read is worse than no folder; test creates folder+fonts+sub0.ass, calls `discard`, asserts `!folder.exists()`.
#[test]
fn a_discarded_film_leaves_no_folder_for_a_later_probe_to_trust() {
    let dir = std::env::temp_dir().join(format!("subtitle-discard-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let film = dir.join("episode.mkv");
    std::fs::write(&film, b"stand-in").expect("a stand-in film is writable");

    let folder = film_folder(&film);
    std::fs::create_dir_all(folder.join(FONTS_FOLDER)).expect("the copy folder is creatable");
    std::fs::write(folder.join("sub0.ass"), b"[Script Info]\n")
        .expect("a stand-in copy is writable");

    discard(&film);

    assert!(
        !folder.exists(),
        "what a failed or dropped pass wrote goes with it: a later probe reads the folder as an \
         answer, and half a copy is not one"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// With `video_subtitles` off, `request_extraction` returns at its gate (`if !subtitles_wanted()`), so no extraction pass is spawned and `RUNNING.running` stays `None`.
///
/// Geometry is a film that would otherwise extract (`extraction_due`: one subtitle stream, codec `ass` has a small form, no sidecar, no derived answer, `subtitle_extraction_failed` false), so the gate is what held the ask back rather than an empty geometry. Asserted on the `RUNNING` slot (where a spawned pass claims) rather than the filesystem.
#[test]
fn with_the_switch_off_a_film_that_would_be_copied_is_asked_for_nothing() {
    let _setting = VideoSubtitlesSetting::stood_at(false);
    let film = Path::new("hl-subtitles-off.mkv");
    let geometry = VideoGeometry {
        width: 1920,
        height: 1080,
        frame_width: 1920,
        frame_height: 1080,
        crop: None,
        duration: None,
        subtitles: SubtitleStreams { count: 1, first: 0 },
        sidecar: None,
        derived: None,
        subtitle_codecs: vec!["ass".to_string()],
        attachment_codecs: Vec::new(),
        subtitle_extraction_failed: false,
    };

    request_extraction(film, Some(&geometry));

    assert!(
        RUNNING
            .lock()
            .expect("the extraction slot")
            .running
            .is_none(),
        "the switch off claims no slot: the pass that would read the whole film is \
         never spawned"
    );
}

/// With `video_subtitles` off, `resolve` returns `None` even for a marked folder holding `sub0.ass`; with it on the same folder answers.
///
/// Gate lives at the probe (`src/ui/preview_window/video_probe.rs::probe_video_geometry` zeroes subtitle facts when off), and `resolve` re-checks `subtitles_wanted()` as defence in depth for geometries probed while on and passes outliving the switch (`finish` resolves after the switch may have moved).
#[test]
fn with_the_switch_off_an_extracted_folder_is_not_an_answer() {
    let dir = std::env::temp_dir().join(format!("subtitle-gate-resolve-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let film = dir.join("episode.mkv");
    std::fs::write(&film, b"stand-in").expect("a stand-in film is writable");

    let folder = film_folder(&film);
    std::fs::create_dir_all(&folder).expect("the film's own folder is creatable");
    std::fs::write(folder.join("sub0.ass"), b"[Script Info]\n")
        .expect("a stand-in copy is writable");
    std::fs::write(folder.join(FINISHED_MARKER), b"").expect("the pass's own mark is writable");
    let codecs = ["ass".to_string()];

    {
        let _setting = VideoSubtitlesSetting::stood_at(false);
        assert!(
            resolve(&film, &codecs).is_none(),
            "the switch off answers none for a folder the pass finished writing, \
             because no subtitle is drawn from it"
        );
    }

    {
        let _setting = VideoSubtitlesSetting::stood_at(true);
        assert!(
            resolve(&film, &codecs).is_some(),
            "and the switch on answers the copy, as it always was"
        );
    }

    let _ = std::fs::remove_dir_all(&dir);
}

/// With `video_subtitles` off, `video_launch::sidecar_for` returns `None` for a real sidecar beside the film; with it on, the same folder finds it.
///
/// The probe also skips its sidecar leg when off (`src/ui/preview_window/video_probe.rs::probe_video_geometry`); `sidecar_for` re-checks `subtitles_wanted()` itself (`src/ui/preview_window/video_launch.rs::sidecar_for`).
#[test]
fn with_the_switch_off_a_sidecar_beside_the_film_is_not_found() {
    let dir = std::env::temp_dir().join(format!("subtitle-gate-sidecar-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let film = dir.join("episode.mkv");
    std::fs::write(&film, b"stand-in").expect("a stand-in film is writable");
    let sidecar = dir.join("episode.srt");
    std::fs::write(&sidecar, b"1\n00:00:01,000 --> 00:00:02,000\nx\n")
        .expect("a stand-in sidecar is writable");

    {
        let _setting = VideoSubtitlesSetting::stood_at(false);
        assert!(
            video_launch::sidecar_for(&film).is_none(),
            "the switch off answers none for a sidecar that is there, because no \
             subtitle is drawn from it"
        );
    }

    {
        let _setting = VideoSubtitlesSetting::stood_at(true);
        assert_eq!(
            video_launch::sidecar_for(&film),
            Some(sidecar),
            "and the switch on answers the file beside the film, as it always was"
        );
    }

    let _ = std::fs::remove_dir_all(&dir);
}

/// `trim_folder(folder, limit)` shares one budget between two unit kinds under `general_folder`: a top-level directory = one film folder (evicted whole: half its copies are not an answer), a top-level file = one sound entry (one file is one sound). Oldest unit's mtime goes first until `total <= limit`.
#[test]
fn the_trim_gives_up_the_oldest_unit_of_either_kind_and_a_sounds_entry_one_at_a_time() {
    let folder = std::env::temp_dir().join("rust-hover-preview-trim-of-both-kinds");
    let _ = std::fs::remove_dir_all(&folder);
    let film = folder.join("a-film");
    std::fs::create_dir_all(&film).expect("a test folder");
    std::fs::write(film.join("sub0.ass"), vec![0u8; 1000]).expect("a film's extracted copy");

    let first = folder.join("audio-track-0000000000000001");
    std::fs::write(&first, vec![0u8; 100]).expect("a sound's entry");
    let second = folder.join("audio-track-0000000000000002");
    std::fs::write(&second, vec![0u8; 100]).expect("a sound's entry");

    // 1200 bytes total (film folder 1000 + two sound entries 100 each), limit 1100: the film folder
    // was written before either sound entry, so it is the oldest unit and goes whole (total -> 200).
    trim_folder(&folder, 1100);

    assert!(
        !film.exists(),
        "the oldest unit in the folder is the one given up, whichever kind it is"
    );
    assert!(
        first.exists() && second.exists(),
        "and the sounds' entries are counted against the same budget rather than passed over"
    );

    // 200 bytes left, limit 150: only the older sound entry goes (total -> 100 <= 150); a trim of sound
    // entries is one answer at a time, never all of that kind.
    trim_folder(&folder, 150);

    assert!(
        !first.exists(),
        "the older of two entries is the one given up"
    );
    assert!(
        second.exists(),
        "and the folder's newest entry is left standing"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// A panicking extraction thread still releases its slot: `ReleaseOnDrop::drop` sets `ended` (Release) then calls `slot.release(&extraction)` (`Arc::ptr_eq`), so the next film can `claim`.
///
/// WHY: a slot left claimed with `ended` false would refuse that film's next `claim` (`None` for the same still-wanted path) and make a displacing pass wait out `EXTRACTION_HANDOVER_WAIT_SECS`. Test uses a private `Mutex<Slot>` + `catch_unwind` with `ReleaseOnDrop`; asserts `ended` true and the next `claim` is `Some`.
#[test]
fn a_panicking_extraction_thread_still_releases_its_slot() {
    let slot = Mutex::new(Slot::default());
    let (extraction, displaced) = slot
        .lock()
        .expect("slot lock")
        .claim(Path::new("hl-panic-film.mkv"))
        .expect("an empty slot is claimed");
    assert!(displaced.is_none());

    let panicked = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let _release = ReleaseOnDrop {
            extraction: &extraction,
            slot: &slot,
        };
        panic!("simulated panic inside the extraction thread");
    }));
    assert!(panicked.is_err(), "the simulated thread panicked");
    assert!(
        extraction.ended.load(Ordering::Acquire),
        "the slot holder is marked ended on the way out"
    );
    assert!(
        slot.lock()
            .expect("slot lock")
            .claim(Path::new("hl-next-film.mkv"))
            .is_some(),
        "the slot is free for the next film after the panicking thread left"
    );
}
