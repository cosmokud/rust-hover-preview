use super::*;

/// Writes `bytes` to `name` under a per-tag temp folder and returns the path.
///
/// GOTCHA: the folder is shared per `folder` tag (`%TEMP%/rust-hover-preview-head-<folder>`),
/// so tests reusing a tag and file name overwrite each other.
fn sample(folder: &str, name: &str, bytes: &[u8]) -> PathBuf {
    let folder = std::env::temp_dir().join(format!("rust-hover-preview-head-{folder}"));
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join(name);
    std::fs::write(&path, bytes).expect("a test file");

    path
}

/// The eight-byte PNG signature (`89 50 4E 47 0D 0A 1A 0A`).
///
/// XREF: also used by `src/formats/native_formats.rs` tests through
/// `crate::formats::head::tests`.
pub(crate) fn png_open() -> Vec<u8> {
    vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A]
}

/// One PNG chunk: BE u32 body length, 4-byte type, body, 4 zero bytes in place of the CRC
/// (the walks under test never verify CRCs).
///
/// XREF: also used by `src/formats/native_formats.rs` tests through
/// `crate::formats::head::tests`.
pub(crate) fn png_chunk(kind: &[u8; 4], body: &[u8]) -> Vec<u8> {
    let mut chunk = (body.len() as u32).to_be_bytes().to_vec();
    chunk.extend_from_slice(kind);
    chunk.extend_from_slice(body);
    chunk.extend_from_slice(&[0, 0, 0, 0]);

    chunk
}

/// `GIF89a` header + 1x1 logical screen descriptor, no global colour table (packed byte 0).
///
/// XREF: also used by `src/formats/native_formats.rs` tests through
/// `crate::formats::head::tests`.
pub(crate) fn gif_open() -> Vec<u8> {
    let mut gif = b"GIF89a".to_vec();
    gif.extend_from_slice(&[0x01, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00]);

    gif
}

/// One GIF image block: `0x2C` + 9-byte image descriptor, LZW min code size 2, one 3-byte
/// sub-block and its zero terminator.
///
/// XREF: also used by `src/formats/native_formats.rs` tests through
/// `crate::formats::head::tests`.
pub(crate) fn gif_frame() -> Vec<u8> {
    let mut frame = vec![0x2C];
    frame.extend_from_slice(&[0u8; 9]);
    frame.push(0x02);
    frame.extend_from_slice(&[0x03, 0x00, 0x00, 0x00, 0x00]);

    frame
}

/// One WebP chunk: fourcc, LE u32 body length, body. The caller builds the `RIFF`/`WEBP`
/// container header.
fn webp_chunk(kind: &[u8; 4], body: &[u8]) -> Vec<u8> {
    let mut chunk = kind.to_vec();
    chunk.extend_from_slice(&(body.len() as u32).to_le_bytes());
    chunk.extend_from_slice(body);

    chunk
}

/// Minimal little-endian TIFF: `II*\0`, IFD offset 8, zero IFD entries, then the next-IFD
/// offset — 12 when `next_page`, else 0.
fn tiff(next_page: bool) -> Vec<u8> {
    let mut tiff = b"II*\0".to_vec();
    tiff.extend_from_slice(&8u32.to_le_bytes());
    tiff.extend_from_slice(&0u16.to_le_bytes());
    tiff.extend_from_slice(&if next_page { 12u32 } else { 0u32 }.to_le_bytes());

    tiff
}

#[test]
fn a_still_picture_and_one_that_moves_are_told_apart_by_their_own_bytes() {
    let still_png = sample(
        "still-png",
        "picture.png",
        &[
            png_open(),
            png_chunk(b"IHDR", &[0u8; 13]),
            png_chunk(b"IDAT", &[0]),
        ]
        .concat(),
    );
    let animated_png = sample(
        "animated-png",
        "picture.png",
        &[
            png_open(),
            png_chunk(b"IHDR", &[0u8; 13]),
            png_chunk(b"acTL", &[0u8; 8]),
            png_chunk(b"IDAT", &[0]),
        ]
        .concat(),
    );

    assert_eq!(
        picture_nature(&still_png).map(|nature| nature.form),
        Some(PictureForm::Still)
    );
    assert_eq!(
        picture_nature(&animated_png),
        Some(nature(PictureForm::Plays(PictureFamily::Apng), true, false)),
        "the same `.png` name, and its own `acTL` chunk is what says which it is"
    );

    let still_gif = sample(
        "still-gif",
        "picture.gif",
        &[gif_open(), gif_frame(), vec![0x3B]].concat(),
    );
    let animated_gif = sample(
        "animated-gif",
        "picture.gif",
        &[gif_open(), gif_frame(), gif_frame(), vec![0x3B]].concat(),
    );

    assert_eq!(
        picture_nature(&still_gif).map(|nature| nature.form),
        Some(PictureForm::Still)
    );
    assert_eq!(
        picture_nature(&animated_gif).map(|nature| nature.form),
        Some(PictureForm::Plays(PictureFamily::Gif))
    );

    let mut still_webp = b"RIFF".to_vec();
    still_webp.extend_from_slice(&0u32.to_le_bytes());
    still_webp.extend_from_slice(b"WEBP");
    still_webp.extend_from_slice(&webp_chunk(b"VP8 ", &[0; 8]));

    let mut animated_webp = b"RIFF".to_vec();
    animated_webp.extend_from_slice(&0u32.to_le_bytes());
    animated_webp.extend_from_slice(b"WEBP");
    animated_webp.extend_from_slice(&webp_chunk(b"VP8X", &[0; 10]));
    animated_webp.extend_from_slice(&webp_chunk(b"ANIM", &[0; 6]));

    assert_eq!(
        picture_nature(&sample("still-webp", "picture.webp", &still_webp))
            .map(|nature| nature.form),
        Some(PictureForm::Still)
    );
    assert_eq!(
        picture_nature(&sample("animated-webp", "picture.webp", &animated_webp)),
        Some(nature(PictureForm::Plays(PictureFamily::Webp), true, false))
    );
}

/// ISO base media `ftyp` brands decide still vs sequence.
/// INVARIANT: the whole compatible-brand list is read (`src/formats/head.rs::ftyp_brands`,
/// at most `FTYP_BRANDS_MAX` = 4), not just the major brand: `avif` major with `avis` behind
/// is an animated AVIF; `heic` major with `av01` behind is still HEIC (codec brand, not a
/// container brand).
#[test]
fn an_iso_base_media_sequence_is_told_apart_by_the_brands_it_declares() {
    // `avis` major brand = the AVIF sequence form -> Plays(Heif), moves.
    let mut avif_sequence = b"\x00\x00\x00\x20".to_vec();
    avif_sequence.extend_from_slice(b"ftypavis");
    avif_sequence.extend_from_slice(&[0u8; 16]);

    // `mif1` major + `heic` compatible: `mif1` is the generic HEIF *image* brand (ordinary
    // single-image HEIC uses it too), NOT a sequence brand -> Still, not Plays.
    let mut heic_single_under_mif1 = b"\x00\x00\x00\x20".to_vec();
    heic_single_under_mif1.extend_from_slice(b"ftypmif1");
    heic_single_under_mif1.extend_from_slice(&[0u8; 8]);
    heic_single_under_mif1.extend_from_slice(b"heic");
    heic_single_under_mif1.extend_from_slice(&[0u8; 8]);

    // `msf1` major = the HEIF sequence brand -> Plays(Heif).
    let mut heif_sequence = b"\x00\x00\x00\x20".to_vec();
    heif_sequence.extend_from_slice(b"ftypmsf1");
    heif_sequence.extend_from_slice(&[0u8; 16]);

    // Animated AVIF as usually written: `avif` major with `avis` behind it. Reading only the
    // major brand misses the sequence.
    let mut avis_behind_avif = b"\x00\x00\x00\x28".to_vec();
    avis_behind_avif.extend_from_slice(b"ftypavif");
    avis_behind_avif.extend_from_slice(&[0u8; 8]);
    avis_behind_avif.extend_from_slice(b"avis");
    avis_behind_avif.extend_from_slice(&[0u8; 8]);

    // Still AVIF: `avif` major, no sequence brand (`avis`/`msf1`) behind it.
    let mut single = b"\x00\x00\x00\x20".to_vec();
    single.extend_from_slice(b"ftypavif");
    single.extend_from_slice(&[0u8; 16]);

    // Still HEIC: the ordinary camera `.heic` (major `heic`, no sequence brand).
    let mut heic_single = b"\x00\x00\x00\x20".to_vec();
    heic_single.extend_from_slice(b"ftypheic");
    heic_single.extend_from_slice(&[0u8; 16]);

    assert_eq!(
        picture_nature(&sample("avis", "picture.avif", &avif_sequence)),
        Some(nature(PictureForm::Plays(PictureFamily::Heif), true, false)),
        "an `avis` brand is a sequence in time, and it is played"
    );
    assert_eq!(
        picture_nature(&sample("msf1", "picture.heic", &heif_sequence)),
        Some(nature(PictureForm::Plays(PictureFamily::Heif), true, false)),
        "`msf1` is the HEIF sequence brand, and it is a sequence whatever it codes with"
    );
    assert_eq!(
        picture_nature(&sample(
            "avis-behind-avif",
            "picture.avif",
            &avis_behind_avif
        )),
        Some(nature(PictureForm::Plays(PictureFamily::Heif), true, false)),
        "an `avis` behind an `avif` is still a sequence: the major brand is not the only brand"
    );
    assert_eq!(
        picture_nature(&sample("avif", "picture.avif", &single)),
        Some(nature(PictureForm::Still, false, false))
    );
    assert_eq!(
        picture_nature(&sample("heic", "picture.heic", &heic_single)),
        Some(nature(PictureForm::Still, false, false)),
        "a `heic` with no sequence brand behind it is the still picture a camera writes"
    );
    assert_eq!(
        picture_nature(&sample("mif1", "picture.heic", &heic_single_under_mif1)),
        Some(nature(PictureForm::Still, false, false)),
        "`mif1` is the generic HEIF *image* brand, and a single-image HEIC is written \
         under it — treating it as a sequence would give every camera photo the \
         animated scale"
    );

    // `av01` is a codec brand, not a container brand: `heic` major + `av01` compatible stays
    // Still/`heic` (`head.rs` reads `av01` as AVIF only in the major-brand slot).
    let mut heic_coded_with_av1 = b"\x00\x00\x00\x20".to_vec();
    heic_coded_with_av1.extend_from_slice(b"ftypheic");
    heic_coded_with_av1.extend_from_slice(&[0u8; 8]);
    heic_coded_with_av1.extend_from_slice(b"av01");
    heic_coded_with_av1.extend_from_slice(&[0u8; 8]);

    assert_eq!(
        picture_nature(&sample("heic-av01", "picture.heic", &heic_coded_with_av1)),
        Some(nature(PictureForm::Still, false, false)),
        "an `av01` behind a `heic` is the codec it was made with, not an AVIF"
    );

    let mng = sample("mng", "picture.mng", &[0x8A, b'M', b'N', b'G', 0, 0, 0, 0]);
    assert_eq!(
        picture_nature(&mng),
        Some(nature(PictureForm::Unplayable, true, false))
    );
}

/// JPEG XL is recognized in both its forms — naked codestream (`FF 0A`) and container
/// (`00 00 00 0C JXL ...`) — by `src/readers/jxl_image.rs::begins_like_jxl` in
/// `src/formats/head.rs::facts`.
///
/// Whether it moves is NOT answered from the front: the animation flag is in the
/// codestream's image header, behind the container box, so `head.rs::facts` asks
/// `src/readers/jxl_image.rs::is_animated`. These fixtures carry no valid codestream, so
/// `is_animated` is false and both answer Still; bytes matching neither signature leave the
/// front unsettled (`None`).
#[test]
fn a_jpeg_xl_is_recognised_in_both_the_forms_it_arrives_in() {
    let codestream = sample(
        "jxl-codestream",
        "picture.jxl",
        &[0xFF, 0x0A, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00],
    );
    let container = sample(
        "jxl-container",
        "picture.jxl",
        &[b"\x00\x00\x00\x0CJXL \r\n\x87\n".to_vec(), vec![0u8; 16]].concat(),
    );

    // Neither fixture carries a codestream, so `is_animated` is false: both are JPEG XL and
    // answer Still rather than leaving the front unsettled.
    assert_eq!(
        picture_nature(&codestream),
        Some(nature(PictureForm::Still, false, false)),
        "a naked codestream is a JPEG XL"
    );
    assert_eq!(
        picture_nature(&container),
        Some(nature(PictureForm::Still, false, false)),
        "the container form is a JPEG XL too"
    );

    // Bytes matching neither JXL signature leave the front unsettled.
    assert_eq!(
        picture_nature(&sample("jxl-none", "picture.jxl", b"not a jpeg xl")),
        None
    );
}

/// TIFF next-IFD != 0 and ICO image count > 1 are `Paged` (still, `moves == false`), never an
/// animation.
#[test]
fn more_than_one_page_is_not_a_thing_that_moves() {
    let single = sample("tiff-one", "page.tif", &tiff(false));
    let paged = sample("tiff-many", "page.tif", &tiff(true));

    assert_eq!(
        picture_nature(&single).map(|nature| nature.form),
        Some(PictureForm::Still)
    );
    assert_eq!(
        picture_nature(&paged).map(|nature| nature.form),
        Some(PictureForm::Paged)
    );

    for path in [&single, &paged] {
        assert!(
            picture_nature(path).is_some_and(|nature| !nature.moves),
            "a TIFF with more pages than one is pages, not an animation"
        );
    }

    let one_icon = sample("ico-one", "icon.ico", &[0x00, 0x00, 0x01, 0x00, 0x01, 0x00]);
    let many_icons = sample(
        "ico-many",
        "icon.ico",
        &[0x00, 0x00, 0x01, 0x00, 0x03, 0x00],
    );

    assert_eq!(
        picture_nature(&one_icon).map(|nature| nature.form),
        Some(PictureForm::Still)
    );
    assert_eq!(
        picture_nature(&many_icons).map(|nature| nature.form),
        Some(PictureForm::Paged)
    );
}

/// A TIFF front under a raw's name (`shot.cr2`) answers `container_of_a_raw = true`; which
/// reader a raw goes to is decided by `src/formats/content_type/probe.rs::classify` with
/// `src/formats/content_type/matchers.rs::names_the_container_of_a_raw`.
#[test]
fn a_tiff_settles_nothing_on_its_own_because_a_raw_is_written_in_one() {
    let raw = sample("tiff-raw", "shot.cr2", &tiff(false));

    assert!(
        picture_nature(&raw).is_some_and(|nature| nature.container_of_a_raw),
        "the front of a raw is the front of a TIFF, and which reader is asked about \
         one is the byte tables' question"
    );
}

/// `head::of` stops at `SHORT_BYTES` (16) when the front settles the picture form; `head::full`
/// reads the whole `PROBE_BYTES` window; an unknown front is read to the full window by `of`.
#[test]
fn the_front_is_read_no_further_where_it_settles_the_question() {
    let png = sample(
        "front",
        "picture.png",
        &[
            png_open(),
            png_chunk(b"IHDR", &[0u8; 13]),
            png_chunk(b"IDAT", &[0]),
        ]
        .concat(),
    );

    let front = of(&png).expect("a head");
    assert_eq!(front.bytes().len(), SHORT_BYTES);
    assert!(!front.complete(), "the rest of the window was not read");

    let whole = full(&png).expect("a head");
    assert!(whole.complete());
    assert!(
        whole.bytes().len() > SHORT_BYTES,
        "the whole window is what the tables are asked about"
    );

    // GOTCHA: an unknown front is read on to the full `PROBE_BYTES` window, because what it is
    // may be further in than the front.
    let unknown = sample("unknown", "data.bin", &[0x11u8; 64]);
    let head = of(&unknown).expect("a head");
    assert!(head.complete());
    assert_eq!(head.bytes().len(), 64);
}

/// Reading past the front never changes `front()` or `nature()` (APNG, animated GIF, paged
/// TIFF).
#[test]
fn both_windows_answer_the_same_question_the_same_way() {
    let png = sample(
        "agree-png",
        "picture.png",
        &[
            png_open(),
            png_chunk(b"IHDR", &[0u8; 13]),
            png_chunk(b"acTL", &[0u8; 8]),
            png_chunk(b"IDAT", &[0u8; 512]),
        ]
        .concat(),
    );
    let gif = sample(
        "agree-gif",
        "picture.gif",
        &[gif_open(), gif_frame(), gif_frame(), vec![0x3B]].concat(),
    );
    let tiff = sample("agree-tiff", "page.tif", &tiff(true));

    for path in [&png, &gif, &tiff] {
        let front = of(path).expect("a head");
        let whole = full(path).expect("a head");

        assert_eq!(
            front.nature(),
            whole.nature(),
            "reading on from the front never changes what the front said"
        );
        assert_eq!(front.front(), whole.front());
    }
}
