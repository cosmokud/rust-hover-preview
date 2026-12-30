use super::*;
use std::time::Instant;

/// `magick_formats` routing for the three name groups, file-less (paths need not exist):
/// - non-engine formats (`is_engine_picture` false): in-app reader, another engine or video —
///   `photo.png`, `photo.jpg`, `render.exr`, `drawing.svg`, `report.pdf`, `notes.txt`,
///   `font.ttf`, `clip.mp4`, `drawing.cdr`;
/// - engine-only names (`is_the_only_reader` true): `scan.dcm`, `picture.xcf`, `picture.miff`;
/// - `[image]` master-list WIC codec files (`is_engine_picture` true, `is_the_only_reader`
///   false): `shot.nef`, `shot.CR3`, `shot.arw`, `shot.dng`, `photo.heic`, `texture.dds` —
///   ImageMagick is the fallback behind the app/WIC readers.
///
/// XREF: `src/formats/magick_formats.rs::{is_engine_picture, is_the_only_reader}`.
#[test]
fn asks_the_engine_only_about_the_names_it_reads() {
    for name in [
        "photo.png",
        "photo.jpg",
        "render.exr",
        "drawing.svg",
        "report.pdf",
        "notes.txt",
        "font.ttf",
        "clip.mp4",
        "drawing.cdr",
    ] {
        assert!(
            !crate::formats::magick_formats::is_engine_picture(Path::new(name)),
            "`{name}` is not one of its formats"
        );
    }

    // Engine-only names: claimed by the `MAGICK` list, no in-app/WIC reader first.
    for name in ["scan.dcm", "picture.xcf", "picture.miff"] {
        assert!(
            crate::formats::magick_formats::is_the_only_reader(Path::new(name)),
            "`{name}` is one of its formats"
        );
    }

    // `[image]` master-list WIC codec files: app/WIC readers first, ImageMagick fallback.
    for name in [
        "shot.nef",
        "shot.CR3",
        "shot.arw",
        "shot.dng",
        "photo.heic",
        "texture.dds",
    ] {
        assert!(
            crate::formats::magick_formats::is_engine_picture(Path::new(name)),
            "`{name}` is one of its formats"
        );
        assert!(
            !crate::formats::magick_formats::is_the_only_reader(Path::new(name)),
            "`{name}` is the readers of this app first"
        );
    }
}

/// `request` queues nothing for a name `is_engine_picture` rejects (routing predicate, not
/// engine availability): the one-slot `WORKER` stays empty. (`request` also gates on
/// `available()` and `refused()`.)
#[test]
fn queues_nothing_for_a_name_it_does_not_read() {
    assert!(
        !WORKER.take_queued(),
        "the slot is empty before anything is asked of the engine"
    );

    request(Path::new("photo.png"), (1920, 1080), 7);

    assert!(
        !WORKER.take_queued(),
        "the engine is not asked about a name no list of its own holds"
    );
}

/// `png_dimensions` reads only the PNG header (no decode): 8-byte signature, then big-endian
/// width/height at offsets 16..24; both must be > 0. Empty input, non-PNG, truncated before
/// offset 24, or a zero dimension all answer `None`.
#[test]
fn reads_the_size_a_png_says_it_is() {
    let mut png = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
    png.extend_from_slice(&[0, 0, 0, 13]); // IHDR chunk length = 13
    png.extend_from_slice(b"IHDR");
    png.extend_from_slice(&1600u32.to_be_bytes());
    png.extend_from_slice(&1200u32.to_be_bytes());

    assert_eq!(png_dimensions(&png), Some((1600, 1200)));

    // Empty, non-PNG, truncated inside the header, zero width.
    assert_eq!(png_dimensions(b""), None);
    assert_eq!(png_dimensions(b"%PDF-1.4"), None);
    assert_eq!(png_dimensions(&png[..18]), None);

    let mut empty = png.clone();
    empty[16..20].copy_from_slice(&0u32.to_be_bytes());
    assert_eq!(png_dimensions(&empty), None);

    // Header size is the rendered size, not the requested room: `-resize WxH>` only shrinks,
    // so a smaller source keeps its own dimensions.
    let mut smaller = png.clone();
    smaller[16..20].copy_from_slice(&800u32.to_be_bytes());
    smaller[20..24].copy_from_slice(&600u32.to_be_bytes());
    assert_eq!(png_dimensions(&smaller), Some((800, 600)));
}

#[test]
fn bracketed_and_at_paths_use_stdin_literal_input_while_normal_paths_stay_direct() {
    assert_eq!(
        magick_input_for(Path::new(r"C:\photos\shot.nef")),
        MagickInput::Path(Path::new(r"C:\photos\shot.nef"))
    );
    assert_eq!(
        magick_input_for(Path::new(r"C:\photos\shot[1].png")),
        MagickInput::Stdin("png:-".to_string())
    );
    assert_eq!(
        magick_input_for(Path::new(r"C:\photos\shot[1].NEF")),
        MagickInput::Stdin("nef:-".to_string())
    );
    assert_eq!(
        magick_input_for(Path::new(r"C:\photos\shot.png[1]")),
        MagickInput::Stdin("-".to_string())
    );
    assert_eq!(
        magick_input_for(Path::new("@list.png")),
        MagickInput::Stdin("png:-".to_string())
    );
}

/// `hold`/`developed`/`take_developed`: one `Held` picture in `LAST`, matched by `key_of(file)`
/// (path + len + mtime). `take_developed` consumes it, so a replay of the same hover gets
/// `None`; a take for another file returns `None` without consuming the held picture.
#[test]
fn hands_the_picture_it_developed_over_once() {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-magick-tests")
        .join("holding");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let raw = folder.join("shot.nef");
    let other = folder.join("other.nef");
    std::fs::write(&raw, b"a raw, of a sort").expect("a written file");
    std::fs::write(&other, b"another").expect("a written file");

    let held = || Held {
        key: key_of(&raw),
        width: 1600,
        height: 1200,
        png: vec![0x89, b'P', b'N', b'G'],
    };

    hold(held());
    assert!(developed(&raw), "the picture is in hand");
    assert!(!developed(&other), "and it is not another file's");

    let taken = take_developed(&raw).expect("the picture");
    assert_eq!((taken.width, taken.height), (1600, 1200));
    assert!(!developed(&raw), "and there is one of it");
    assert!(
        take_developed(&raw).is_none(),
        "which cannot be taken twice"
    );

    // Taking for another file does not consume the held picture.
    hold(held());
    assert!(take_developed(&other).is_none());
    assert!(
        developed(&raw),
        "so the picture it is holding is still there"
    );
    take_developed(&raw);

    let _ = std::fs::remove_dir_all(&folder);
}

/// `DEVELOPED_SIZE`/`REFUSED` are keyed by `key_of` (path + len + mtime): a rewritten file gets
/// a new key, so both its size and its refusal miss. `clear_refused` is the resume-from-sleep
/// reset (`src/engines/imagemagick_render.rs::clear_refused`); otherwise a refusal lasts for
/// the run.
#[test]
fn remembers_an_answer_for_the_version_of_the_file_it_was_read_from() {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-magick-tests")
        .join("remembering");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let raw = folder.join("shot.nef");
    std::fs::write(&raw, b"a raw, of a sort").expect("a written file");

    remember(&key_of(&raw), (1600, 1200));
    refuse(&key_of(&raw));
    assert_eq!(dimensions(&raw), Some((1600, 1200)));
    assert!(refused(&raw));

    // Resume-from-sleep reset: drops a refusal that the suspend may have caused.
    clear_refused();
    assert!(!refused(&raw));
    refuse(&key_of(&raw));
    assert!(refused(&raw));

    assert_eq!(dimensions(&folder.join("other.nef")), None);
    assert!(!refused(&folder.join("other.nef")));

    // Rewritten file: new key, so size and refusal both miss.
    std::fs::write(&raw, b"a raw, edited and then some").expect("a written file");
    assert_eq!(dimensions(&raw), None);
    assert!(!refused(&raw));

    let _ = std::fs::remove_dir_all(&folder);
}

/// `raw_geometry`: pixels = len * 8 / `raw_sample_bits` (extension -> bits/pixel, case-insensitive);
/// tries `PICTURE_PROPORTIONS` in order and takes the first exact fit (`pixels % height == 0`,
/// `width * down == height * across`, both sides 8..=65535).
///
/// Checked here: common photo lengths (24-bit rgb, 32-bit rgba, 8-bit gray, 1-bit mono), the
/// 16:9 vs 1:1 tie (1920x1080 and 1440x1440 have equal pixel counts; table order picks 16:9),
/// non-dump extensions (`.NEF`, `.png`), non-integral pixel lengths, and zero/tiny dumps.
#[test]
fn works_a_raw_samples_shape_out_of_its_own_length() {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-magick-tests")
        .join("geometry");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let dump = |name: &str, bytes: u64| {
        let path = folder.join(name);
        // Sparse file: only the length matters, set via set_len without allocating bytes.
        let file = std::fs::File::create(&path).expect("a written dump");
        file.set_len(bytes).expect("a dump of that length");
        path
    };

    // Common shapes: 24-bit rgb, 8-bit gray, 32-bit rgba.
    assert_eq!(
        raw_geometry(&dump("a.rgb", 640 * 480 * 3)),
        Some((640, 480))
    );
    assert_eq!(raw_geometry(&dump("b.gray", 800 * 600)), Some((800, 600)));
    assert_eq!(
        raw_geometry(&dump("c.rgba", 1920 * 1080 * 4)),
        Some((1920, 1080))
    );
    assert_eq!(
        raw_geometry(&dump("d.rgb", 2560 * 1440 * 3)),
        Some((2560, 1440))
    );
    assert_eq!(
        raw_geometry(&dump("e.rgb", 3840 * 2160 * 3)),
        Some((3840, 2160))
    );

    // 1920x1080 (16:9) also squares to 1440x1440 pixels; table order picks 16:9 first.
    let wide = raw_geometry(&dump("f.gray", 1920 * 1080)).expect("a shape");
    assert_eq!(wide, (1920, 1080));
    assert_ne!(wide.0, wide.1, "the longer side is the width");

    // mono/group4: 1 bit per pixel (1024 * 768 / 8 bytes).
    assert_eq!(
        raw_geometry(&dump("g.mono", 1024 * 768 / 8)),
        Some((1024, 768))
    );

    // Non-dump extension, non-integral pixel count, zero length, tiny length: all None.
    assert!(
        !is_raw_sample(&dump("h.NEF", 1024)),
        "a camera raw is a container rather than a dump"
    );
    assert!(!is_raw_sample(&dump("j.png", 64)));
    assert!(
        is_raw_sample(&dump("i.RGB", 64)),
        "whatever case it is written in"
    );
    assert_eq!(raw_geometry(&dump("k.nef", 640 * 480 * 3 + 64)), None);
    assert_eq!(raw_geometry(&dump("l.rgb", 100)), None, "not a whole pixel");
    assert_eq!(raw_geometry(&dump("m.gray", 0)), None);
    assert_eq!(
        raw_geometry(&dump("n.rgb", 7)),
        None,
        "too small to be a picture"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `integer_sqrt`: floor square root, exact across the f64-sqrt boundary cases a file length
/// reaches (0, 3, 8, 10_001, 2^32).
#[test]
fn takes_an_exact_square_root() {
    for (value, root) in [
        (0u64, 0u64),
        (1, 1),
        (3, 1),
        (4, 2),
        (8, 2),
        (9, 3),
        (10_000, 100),
        (10_001, 100),
        (4_294_967_296, 65_536),
    ] {
        assert_eq!(integer_sqrt(value), root, "the square root of {value}");
    }
}

/// `supervisor::end_hung` ends only the recorded process once the run has outrun the bound:
/// first call with `engine_give_up()` leaves the stand-in running (not yet outrun); second with
/// `Duration::ZERO` makes it outrun, `terminate_owned` verifies recorded image + start time
/// and ends it.
///
/// Stand-in `ping.exe -n 30` holds `engine_processes::STAND_IN` and
/// `supervisor::IN_FLIGHT_TAKEN` (process-wide test locks); `record("ping.exe", pid)` supplies
/// the identity `terminate_owned` re-verifies. The real bound is `engine_give_up()` /
/// `supervisor::outran`; this test only checks the decision reaches the process.
#[test]
fn ends_a_conversion_only_once_it_has_outrun_the_give_up() {
    let _stand_in = crate::app::engine_processes::STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let _in_flight = crate::engines::supervisor::IN_FLIGHT_TAKEN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let mut engine = crate::app::engine_processes::hidden_command("ping")
        .args(["-n", "30", "127.0.0.1"])
        .stdout(std::process::Stdio::null())
        .spawn()
        .expect("a process to stand in for the engine");
    let pid = engine.id();

    assert!(
        crate::app::engine_processes::processes_named("ping.exe").contains(&pid),
        "the stand-in runs the image the record below names it by"
    );
    crate::app::engine_processes::record("ping.exe", pid);

    // Fresh run, not yet over the bound: process left alone.
    supervisor::begin(Adapter::ImageMagick, Path::new("shot.nef"), pid);
    supervisor::end_hung(
        Adapter::ImageMagick,
        crate::config::config::engine_give_up(),
    );
    assert!(
        crate::app::engine_processes::is_running(pid),
        "a conversion that has just started is not an engine to end"
    );

    // Duration::ZERO: run outrun, so terminate_owned ends the recorded process.
    supervisor::end_hung(Adapter::ImageMagick, Duration::ZERO);
    assert!(
        !crate::app::engine_processes::is_running(pid),
        "the engine a conversion has outrun is ended"
    );

    supervisor::stop(Adapter::ImageMagick);
    let _ = engine.wait();
}

/// `find_engine()` returns only `ENGINE_IMAGE` (`magick.exe`) or `LEGACY_ENGINE_IMAGE`
/// (`convert.exe`), and `convert.exe` only from an `ImageMagick*` install folder — never
/// Windows' own `convert.exe` on `PATH` (the PATH search looks for `magick.exe` only).
/// `available()` must agree with `find_engine().is_some()`. Expectations adapt to what this
/// machine has installed.
#[test]
fn finds_the_engine_where_it_installs_and_never_a_system_tool() {
    let found = find_engine();

    if let Some(program) = &found {
        let name = program
            .file_name()
            .and_then(|name| name.to_str())
            .unwrap_or_default();
        assert!(
            name.eq_ignore_ascii_case(ENGINE_IMAGE)
                || name.eq_ignore_ascii_case(LEGACY_ENGINE_IMAGE),
            "the engine runs under one of its own two names"
        );

        if name.eq_ignore_ascii_case(LEGACY_ENGINE_IMAGE) {
            let folder = program
                .parent()
                .and_then(|folder| folder.file_name())
                .and_then(|folder| folder.to_str())
                .unwrap_or_default();
            assert!(
                folder.starts_with("ImageMagick"),
                "the older name is only ever ImageMagick's own folder, not a system tool"
            );
        }
    }

    assert_eq!(
        available(),
        found.is_some(),
        "and whether an engine is installed is the answer this app goes by"
    );
}

/// Manual probe (starts the installed ImageMagick), prints only — no assertions:
/// `magick -size 1200x800 gradient:red-blue` writes a source PNG, then `convert` runs twice
/// (rooms 1920x1080 and 600x400) printing byte count + `png_dimensions`, and once on a
/// non-picture `probe.xcf` (expected `None`). Removes its probe folder at the end; `convert`
/// writes to stdout (`png:-`) so a conversion leaves nothing on disk.
/// Run: `cargo test -- --ignored --nocapture engine_conversion_probe`.
#[test]
#[ignore = "starts the installed ImageMagick"]
fn engine_conversion_probe() {
    let Some(program) = ENGINE.as_ref() else {
        println!("no ImageMagick installed: nothing to measure");
        return;
    };
    println!("engine: {}", program.display());

    let folder = std::env::temp_dir().join("rust-hover-preview-magick-probe");
    std::fs::create_dir_all(&folder).expect("a probe folder");

    // Source picture generated by the engine itself (same -size + gradient for any format).
    let sample = folder.join("probe-source.png");
    let made = crate::app::engine_processes::hidden_command(program)
        .args(["-size", "1200x800", "gradient:red-blue"])
        .arg(format!("png:{}", sample.display()))
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .status();
    println!("a picture to convert: {made:?}");

    let started = Instant::now();
    let first = convert(program, &sample, (1920, 1080));
    println!(
        "first conversion: {:?} bytes in {:?}",
        first.as_ref().map(Vec::len),
        started.elapsed()
    );
    println!(
        "and its size, from its own header: {:?} — the picture fitted into the room",
        first.as_deref().and_then(png_dimensions)
    );

    let started = Instant::now();
    let again = convert(program, &sample, (600, 400));
    println!(
        "again, at a smaller room: {:?} bytes in {:?}, size {:?}",
        again.as_ref().map(Vec::len),
        started.elapsed(),
        again.as_deref().and_then(png_dimensions)
    );

    // Unreadable file: convert returns None (no bytes, nothing held).
    let broken = folder.join("probe.xcf");
    std::fs::write(&broken, b"not a picture at all").expect("a written file");
    println!(
        "a file it cannot read: {:?}",
        convert(program, &broken, (1920, 1080))
    );

    let _ = std::fs::remove_dir_all(&folder);
}
