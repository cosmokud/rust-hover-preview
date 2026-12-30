use super::*;

/// `.cr3` Canon raw: an `ftyp` box with brand `crx ` that a plain ISO-BMFF check would call a
/// video. `signatures::SIGNATURES` names it `cr3`, so `.cr3` agrees -> `Unknown` and `shot.bin`
/// overrides -> `Kind(Images)`.
#[test]
fn a_canon_raw_is_a_picture_rather_than_the_video_its_box_looks_like() {
    let mut head = vec![0u8; 32];
    head[..4].copy_from_slice(&0x18u32.to_be_bytes());
    head[4..8].copy_from_slice(b"ftyp");
    head[8..12].copy_from_slice(b"crx ");
    head[12..16].copy_from_slice(&1u32.to_be_bytes());
    head[16..20].copy_from_slice(b"crx ");
    head[20..24].copy_from_slice(b"isom");

    assert_eq!(
        classified("shot.cr3", &head),
        Content::Unknown,
        "the content agrees with the raw's own name"
    );
    assert_eq!(
        classified("shot.bin", &head),
        Content::Kind(PreviewType::Images),
        "and a raw under another name is still a picture"
    );
}

/// A name and content that disagree resolve to the content's kind: `classify` overrides the
/// extension the file was routed by (MP4 -> `Videos`, PNG/GIF -> `Images`, MPEG-TS -> `Videos`,
/// PostScript -> `Vector`).
#[test]
fn a_disagreement_is_answered_with_the_kind_the_content_belongs_to() {
    assert_eq!(
        classified("film.docx", b"\x00\x00\x00\x20ftypisom"),
        Content::Kind(PreviewType::Videos),
        "an MP4 under a document's name is a video"
    );
    assert_eq!(
        classified("drawing.cdr", b"\x89PNG\x0D\x0A\x1A\x0A"),
        Content::Kind(PreviewType::Images),
        "a picture under a drawing's name is a picture"
    );
    assert_eq!(
        classified("sheet.wpd", b"GIF89a"),
        Content::Kind(PreviewType::Images),
        "and a GIF is a picture wherever it is found"
    );
    // MPEG-TS is named only by `signatures::SIGNATURES` (`infer` has no entry): four `0x47`
    // sync bytes one packet apart, the probe `video_formats::has_mpegts_packets` shares with
    // `video_formats::matches_any_video_list` for the `.ts`/`.mts` names the text lists also claim.
    let transport_stream = {
        let mut probe = vec![0u8; 188 * 4];
        for packet in 0..4 {
            probe[packet * 188] = 0x47;
        }
        probe
    };
    assert_eq!(
        classified("film.docx", &transport_stream),
        Content::Kind(PreviewType::Videos),
        "a transport stream under a document's name is a video"
    );
    assert_eq!(
        classified("letter.docx", b"%!PS-Adobe-3.0"),
        Content::Kind(PreviewType::Vector),
        "and PostScript is the drawing the vector list reads"
    );
}

/// Agreement -> `Content::Unknown`: the own extension is one of the names the content answered
/// with (first spelling or an alias like `mjpeg`), so no override is recorded.
#[test]
fn agreement_is_no_opinion() {
    assert_eq!(
        classified("shot.png", b"\x89PNG\x0D\x0A\x1A\x0A"),
        Content::Unknown
    );
    assert_eq!(
        classified("film.mkv", &[0x1A, 0x45, 0xDF, 0xA3]),
        Content::Unknown
    );
    assert_eq!(
        classified("film.mp4", b"\x00\x00\x00\x20ftypisom"),
        Content::Unknown
    );
    assert_eq!(
        classified("picture.mjpeg", &[0xFF, 0xD8, 0xFF, 0xE0]),
        Content::Unknown,
        "a motion JPEG is a video by name as well as a picture by content"
    );
    // DXF: agreement returns `Unknown` so routing decides between the 3D viewer (`[f3d]` +
    // `model_formats::dxf::is_3d`) and the 2D render engine (`routing::claim_libre` /
    // `routing::claim_models`). `classify` answering `Kind(Libre)` here would hand every 3D
    // drawing to the engine that cannot draw it.
    assert_eq!(
        classified("drawing.dxf", b"0\r\nSECTION\r\n"),
        Content::Unknown,
        "a DXF under its own name is the router's to settle"
    );
    // Verbatim DXF right-justifies group codes in three columns (opens `  0`), optionally after
    // a UTF-8 BOM: `model_formats::ascii_dxf` strips the BOM and up to `DXF_CODE_PAD` (4)
    // spaces/tabs, so it is still the same drawing and the same answer.
    for front in [
        &b"  0\r\nSECTION\r\n"[..],
        &b"\xEF\xBB\xBF\t 0\nSECTION\n  2\nENTITIES\n"[..],
    ] {
        assert_eq!(
            classified("drawing.dxf", front),
            Content::Unknown,
            "a padded drawing is the drawing an unpadded one is"
        );
    }
    assert_eq!(
        classified("drawing.txt", b"  0\r\nSECTION\r\n"),
        Content::Kind(PreviewType::Libre),
        "and a padded one under another name is still read as a drawing"
    );
}

/// A container is not a kind: zip and OLE compound files are deliberately unnamed by `infer`
/// (`names_of` returns `None` for zip) and by `signatures::SIGNATURES`, so `.odt`/`.docx`/`.zip`
/// all stay `Unknown` and the name's list decides (`KIND_BY_NAME` first for names it holds,
/// else the routing lists).
#[test]
fn a_box_is_left_to_the_name() {
    for name in ["letter.odt", "report.docx", "bundle.zip"] {
        assert_eq!(
            classified(name, b"PK\x03\x04\x14\x00\x00\x00"),
            Content::Unknown,
            "`{name}` is a zip, and a zip is not a kind"
        );
    }

    // OLE compound header (`.doc`, `.xls`, `.ppt`): a box like zip, `Unknown` so the name's list
    // decides.
    assert_eq!(
        classified("letter.doc", b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"),
        Content::Unknown
    );
}

/// Headless formats fall through `detected_names` (`None`) to `kind_by_name`: `KIND_BY_NAME`
/// answers `Kind` from the extension alone because no byte probe can settle these names.
#[test]
fn a_format_no_signature_names_is_answered_by_the_name_it_carries() {
    // `ty`/`ty+` (TiVo: chunk headers 128 KiB apart, beyond the probe) and `cin` (Cineon:
    // FFmpeg demuxer removed): `KIND_BY_NAME` video names no head can settle.
    assert_eq!(
        classified("recording.ty", b"\x00"),
        Content::Kind(PreviewType::Videos)
    );
    assert_eq!(
        classified("clip.ty+", b"\x00"),
        Content::Kind(PreviewType::Videos),
        "a name the lists carry and no signature does is answered as it is written"
    );
    assert_eq!(
        classified("film.cin", b"\x01\x02\x03\x04"),
        Content::Kind(PreviewType::Videos)
    );

    // Flat OpenDocument (`fodt`): signature is its own XML markup (deliberately absent from
    // `signatures::SIGNATURES`); the name table answers `Kind(Libre)`.
    assert_eq!(
        classified("sheet.fodt", b"<?xml version=\"1.0\" encoding=\"UTF-8\"?>"),
        Content::Kind(PreviewType::Libre)
    );

    // WordPerfect header (`\xFFWPC`, document file-type byte 10) -> `signatures::SIGNATURES`
    // names it `wpd` -> `classify` overrides `.docx` to `Libre`. A `.wpd` without that header
    // matches nothing and is not in `KIND_BY_NAME` either -> `Unknown`.
    assert_eq!(
        classified("letter.docx", b"\xFFWPC\x00\x00\x00\x00\x01\x0A"),
        Content::Kind(PreviewType::Libre),
        "a WordPerfect document under a document's name is the engine's"
    );
    assert_eq!(
        classified("letter.wpd", b"nothing in here is a signature"),
        Content::Unknown
    );

    // iWork `key` (a zip package): zip bytes are unnamed (`names_of` `None`), so the name table
    // answers `Kind(Libre)`, matching `[libre]`.
    assert_eq!(
        classified("deck.key", b"PK\x03\x04\x14\x00\x00\x00"),
        Content::Kind(PreviewType::Libre)
    );
}

/// Packages declaring their MIME type in a stored `mimetype` first entry (`signatures::SIGNATURES`
/// `Matcher::Package` / `matchers::is_declared_package`) are the one container shape named by
/// content: OpenDocument/StarOffice -> `Libre`, Krita -> `Design`, EPUB -> `Calibre`. The
/// declaration is the document's own answer, not the zip box's.
#[test]
fn a_package_is_answered_by_the_type_it_declares() {
    assert_eq!(
        classified(
            "film.docx",
            &declared_package("application/vnd.oasis.opendocument.graphics")
        ),
        Content::Kind(PreviewType::Libre),
        "a drawing is the render engine's, whatever the file is called"
    );
    assert_eq!(
        classified(
            "film.docx",
            &declared_package("application/vnd.sun.xml.writer")
        ),
        Content::Kind(PreviewType::Libre),
        "and so is a StarOffice document of the XML generation"
    );
    assert_eq!(
        classified("photo.png", &declared_package("application/x-krita")),
        Content::Kind(PreviewType::Design),
        "while a Krita project is a design document"
    );

    // Subtype trap: `…opendocument.graphics` prefixes `…graphics-template`. `is_declared_package`
    // requires the byte after the MIME (`P`, next zip record), so a template matches only its own
    // longer type.
    assert!(!is_declared_package(
        &declared_package("application/vnd.oasis.opendocument.graphics-template"),
        b"application/vnd.oasis.opendocument.graphics"
    ));
    assert!(is_declared_package(
        &declared_package("application/vnd.oasis.opendocument.graphics-template"),
        b"application/vnd.oasis.opendocument.graphics-template"
    ));

    // A zip with no first-entry stored `mimetype` (Office package, deflated-mimetype
    // OpenDocument, plain archive) matches no package signature -> `Unknown`; the name decides.
    assert_eq!(
        classified("letter.docx", b"PK\x03\x04\x14\x00\x00\x00"),
        Content::Unknown
    );
}

/// `.pdb` is two formats: the Palm OS database the render engine reads (`Kind(Libre)` via
/// `GUARDS` -> `matchers::palm_ebook_or_program_database`) and the Microsoft program database
/// (`Foreign`, no engine). A `.pdb` matching neither is also `Foreign` (the name never decides).
#[test]
fn the_two_formats_one_name_holds_are_told_apart() {
    let ebook = palm_database("Huckleberry Finn", b"TEXt", b"REAd");
    assert_eq!(
        classified("book.pdb", &ebook),
        Content::Kind(PreviewType::Libre),
        "a Palm OS ebook is the document the engine draws"
    );

    // MSF 7.00 / 2.00 program databases are `Foreign`: no preview, no engine.
    let program_database = {
        let mut probe = b"Microsoft C/C++ MSF 7.00\r\n\x1aDS\x00\x00\x00".to_vec();
        probe.resize(1024, 0);
        probe
    };
    assert_eq!(
        classified("app.pdb", &program_database),
        Content::Foreign,
        "a program database starts no engine"
    );
    assert_eq!(
        classified(
            "app.pdb",
            b"Microsoft C/C++ program database 2.00\r\n\x1aJG"
        ),
        Content::Foreign,
        "and neither does one of the version before it"
    );

    // Anything else under `.pdb` (no Palm header, no program-DB header) is `Foreign`: the guard
    // never falls back to the name.
    assert_eq!(
        classified("data.pdb", b"\x00\x01\x02\x03"),
        Content::Foreign
    );
    assert_eq!(
        classified("data.pdb", b"not a database of any kind"),
        Content::Foreign
    );
}

/// INVARIANT: no `KIND_BY_NAME` extension may appear in any `signatures::SIGNATURES` entry's
/// names (a byte signature must not be shadowed by the name table). `.ts`/`.mts` are shared with
/// the text lists, so only the bytes decide: a non-packet `.ts` stays `Unknown` (text list ->
/// TypeScript).
#[test]
fn a_name_a_signature_answers_is_not_answered_by_its_name() {
    for (extension, _) in KIND_BY_NAME {
        for signature in SIGNATURES {
            assert!(
                !signature
                    .names
                    .iter()
                    .any(|name| name.eq_ignore_ascii_case(extension)),
                "`{extension}` is answered by a signature, so the name must not answer"
            );
        }
    }

    assert_eq!(
        classified("app.ts", b"const x: number = 1;\n"),
        Content::Unknown,
        "a TypeScript file is left to the text list it is named under"
    );
}

/// Drift guard: every `KIND_BY_NAME` entry must be claimed by its kind's default list, in the
/// routing claim order — video lists (`video_formats::claims_any_video_name`) first, then
/// `lists::LIBRE`, then `lists::CALIBRE`; panic if none claims it. Removing a name from a list
/// (e.g. `swf`, now an FFmpeg name) requires removing it here too. Shared names like `dif` live
/// in `GUARDS` (not this table) and are settled by content.
#[test]
fn the_table_holds_the_names_the_lists_hold() {
    let config = AppConfig::default();

    for (extension, kind) in KIND_BY_NAME {
        let named = PathBuf::from(format!("content.{extension}"));

        if crate::formats::video_formats::claims_any_video_name(&named, &config) {
            assert_eq!(*kind, PreviewType::Videos, "`{extension}` is a video name");
            continue;
        }

        if crate::formats::lists::LIBRE.claims(&named, &config) {
            assert_eq!(
                *kind,
                PreviewType::Libre,
                "`{extension}` is the engine's name"
            );
            continue;
        }

        if crate::formats::lists::CALIBRE.claims(&named, &config) {
            assert_eq!(
                *kind,
                PreviewType::Calibre,
                "`{extension}` is the ebook engine's name"
            );
            continue;
        }

        panic!("`{extension}` is not a name any list carries");
    }
}

/// Recognized but un-previewable content -> `Content::Foreign` (`Some(&[])` from `names_of`,
/// or no list claims the format): nothing shown, no engine started.
#[test]
fn a_format_no_kind_previews_is_answered_with_nothing() {
    let executable = {
        let mut probe = vec![0u8; 0x80];
        probe[0] = b'M';
        probe[1] = b'Z';
        probe[0x3C] = 0x40;
        probe[0x40..0x44].copy_from_slice(b"PE\x00\x00");
        probe
    };

    assert_eq!(
        classified("letter.docx", &executable),
        Content::Foreign,
        "an executable under a document's name starts no engine"
    );

    // ELF is `MatcherType::App` too -> `Foreign`.
    let unix_program = {
        let mut probe = vec![0u8; 64];
        probe[..4].copy_from_slice(&[0x7F, b'E', b'L', b'F']);
        probe[4] = 0x02;
        probe[5] = 0x01;
        probe[6] = 0x01;
        probe
    };
    assert_eq!(
        classified("letter.docx", &unix_program),
        Content::Foreign,
        "and neither does a Unix one"
    );
    // Audio overrides names: `infer` `mp3` -> `[audio]` claims `mp3` -> `Kind(Audio)`. `midi`
    // maps to `Some(&[])` -> `Foreign`: neither audio player (Windows media engine, FFmpeg
    // `ffplay`; see `src/readers/audio_track.rs`) decodes MIDI; see `TODO.md`.
    assert_eq!(
        classified("letter.docx", b"ID3\x04\x00\x00\x00\x00\x00\x00"),
        Content::Kind(PreviewType::Audio),
        "a song is not a document either — it is a song"
    );
    assert_eq!(
        classified("tune.docx", b"MThd\x00\x00\x00\x06\x00\x01"),
        Content::Foreign,
        "and a sequence of notes is neither: nothing here plays one"
    );
}

/// Neither `infer` nor `signatures::SIGNATURES` names these bytes and `KIND_BY_NAME` does not hold
/// these extensions -> `Unknown`; the name's lists decide (`.txt` text, `.h264` `[ffmpeg]`
/// video, `.svg` `[vector]`).
#[test]
fn what_has_no_signature_is_left_to_the_name_it_has() {
    assert_eq!(
        classified("stream.h264", b"\x00\x01\x02\x03 not a format at all"),
        Content::Unknown,
        "a `.h264` that is not one is answered by its name like any other file"
    );
    assert_eq!(
        classified("notes.txt", b"just some text\n"),
        Content::Unknown
    );
    assert_eq!(
        classified("drawing.svg", b"<svg xmlns=\"http://www.w3.org/2000/svg\">"),
        Content::Unknown,
        "a document whose signature is its own text is left to the lists"
    );
}

/// Shared-name guards (`probe::GUARDS`): `.vhd` (VHDL source vs Virtual PC disk image) and
/// `.dif` (DIF spreadsheet vs DV stream) are settled by the head when it reads as text (no NUL
/// byte -> `Text` / `Libre`), else by the routing list order (PeaZip for `vhd`, `Videos` for
/// `dif`). A recognized DV signature answers before any name (`Unknown` -> video list).
#[test]
fn a_name_a_language_and_a_format_share_is_settled_by_the_head() {
    // VHDL source under the disk-image name: text head -> GUARDS -> Kind(Text).
    assert_eq!(
        classified(
            "design.vhd",
            b"library ieee;\nuse ieee.std_logic_1164.all;\n"
        ),
        Content::Kind(PreviewType::Text),
        "a VHDL source is the page of text it is written as"
    );

    // Disk images keep the list-order answer: a dynamic `.vhd` matches `signatures::SIGNATURES`
    // as `vhd` (agrees -> `Unknown`), a fixed one is binary (guard's `reads_as_text` false ->
    // `Unknown`); both route by name -> `[peazip]`.
    assert_eq!(
        classified("image.vhd", b"conectix\x00\x00\x00\x00"),
        Content::Unknown,
        "a dynamic image is the listing the name order gives it"
    );
    assert_eq!(
        classified("image.vhd", b"\xEB\x52\x90NTFS    \x00\x02\x08\x00\x00\x00"),
        Content::Unknown,
        "and a fixed one's head is not text"
    );

    // DIF spreadsheet under the video list's DV name: text head -> GUARDS -> Kind(Libre).
    assert_eq!(
        classified("sheet.dif", b"TABLE\n0,1\n\"sheet\"\nVECTORS\n"),
        Content::Kind(PreviewType::Libre),
        "a spreadsheet is the render engine's, whatever the video list says of the name"
    );

    // DV stream: `signatures::SIGNATURES` names it `dv`/`dif` (asked before any name); own `dif`
    // agrees -> `Unknown`, list order -> `Videos`.
    assert_eq!(
        classified("tape.dif", &[0x1F, 0x07, 0x00, 0x3F]),
        Content::Unknown,
        "a stream is the video list's, which is what the order answers for the name"
    );
}

/// Ignored integration probe of real fixtures: `RHP_CONTENT_PROBE` names a folder (expected: one
/// file per listed format plus a few renamed to another kind); prints `of(&path, &config)` for
/// each, exercising `Probe::read`, `CONFIG`'s lists and `ANSWERS` rather than `classify` alone.
#[test]
#[ignore = "reads the files named in RHP_CONTENT_PROBE"]
fn content_probe() {
    let folder = std::env::var("RHP_CONTENT_PROBE").expect("RHP_CONTENT_PROBE is not set");

    let mut paths: Vec<_> = std::fs::read_dir(&folder)
        .expect("the folder named by RHP_CONTENT_PROBE")
        .filter_map(|entry| entry.ok().map(|entry| entry.path()))
        .collect();
    paths.sort();

    let Ok(config) = crate::CONFIG.lock() else {
        return;
    };

    for path in paths {
        println!(
            "{:<16} {:?}",
            path.file_name().unwrap_or_default().to_string_lossy(),
            of(&path, &config)
        );
    }
}
