use super::*;

/// Build a little-endian TIFF (`II`) with IFD0 and Exif IFD (`0x8769` pointer), sorted entries
/// and data areas after each IFD, matching a camera's layout.
fn tiff_with(mut ifd0: Vec<(u16, u16, Vec<u8>)>, exif: Vec<(u16, u16, Vec<u8>)>) -> Vec<u8> {
    let ifd0_size = 2 + (ifd0.len() + 1) * 12 + 4; // +1: the Exif IFD pointer
    let data0_start = 8 + ifd0_size;
    let data0_len: usize = ifd0
        .iter()
        .map(|(_, _, value)| {
            if value.len() > 4 {
                value.len() + (value.len() & 1)
            } else {
                0
            }
        })
        .sum();
    let exif_offset = data0_start + data0_len;
    let exif_size = 2 + exif.len() * 12 + 4;
    let data1_start = exif_offset + exif_size;

    let mut out = Vec::new();
    out.extend_from_slice(b"II");
    out.extend_from_slice(&42u16.to_le_bytes());
    out.extend_from_slice(&8u32.to_le_bytes());

    let mut data0 = Vec::new();
    let write_ifd = |out: &mut Vec<u8>,
                     data: &mut Vec<u8>,
                     data_start: usize,
                     entries: &mut Vec<(u16, u16, Vec<u8>)>| {
        out.extend_from_slice(&(entries.len() as u16).to_le_bytes());
        let mut sorted = std::mem::take(entries);
        sorted.sort_by_key(|(tag, _, _)| *tag);
        for (tag, kind, value) in sorted {
            out.extend_from_slice(&tag.to_le_bytes());
            out.extend_from_slice(&kind.to_le_bytes());
            let count = match kind {
                3 => value.len() / 2,
                4 => value.len() / 4,
                5 => value.len() / 8,
                _ => value.len(),
            };
            out.extend_from_slice(&(count as u32).to_le_bytes());
            if value.len() <= 4 {
                let mut inline = [0u8; 4];
                inline[..value.len()].copy_from_slice(&value);
                out.extend_from_slice(&inline);
            } else {
                let at = data_start + data.len();
                out.extend_from_slice(&(at as u32).to_le_bytes());
                data.extend_from_slice(&value);
                if value.len() & 1 == 1 {
                    data.push(0);
                }
            }
        }
        out.extend_from_slice(&0u32.to_le_bytes());
    };

    ifd0.push((0x8769, 4, (exif_offset as u32).to_le_bytes().to_vec()));
    write_ifd(&mut out, &mut data0, data0_start, &mut ifd0);
    // IFD bytes go out first; out-of-line values accumulate in `data0` and are appended here
    // (data0_start = 8 + ifd0_size).
    out.extend_from_slice(&data0);
    out.extend_from_slice(&(exif.len() as u16).to_le_bytes());
    let mut data1 = Vec::new();
    for (tag, kind, value) in &exif {
        out.extend_from_slice(&tag.to_le_bytes());
        out.extend_from_slice(&kind.to_le_bytes());
        let count = match kind {
            3 => value.len() / 2,
            4 => value.len() / 4,
            5 => value.len() / 8,
            _ => value.len(),
        };
        out.extend_from_slice(&(count as u32).to_le_bytes());
        if value.len() <= 4 {
            let mut inline = [0u8; 4];
            inline[..value.len()].copy_from_slice(value);
            out.extend_from_slice(&inline);
        } else {
            let at = data1_start + data1.len();
            out.extend_from_slice(&(at as u32).to_le_bytes());
            data1.extend_from_slice(value);
            if value.len() & 1 == 1 {
                data1.push(0);
            }
        }
    }
    out.extend_from_slice(&0u32.to_le_bytes());
    out.extend_from_slice(&data1);

    // Offsets: data0 follows IFD0 (data0_start), Exif IFD follows data0 (exif_offset), and
    // data1 follows the Exif IFD (data1_start) and is appended last.
    let _ = exif_size;
    out
}

fn ascii(text: &str) -> Vec<u8> {
    let mut bytes = text.as_bytes().to_vec();
    bytes.push(0);
    bytes
}

fn rational(numerator: u32, denominator: u32) -> Vec<u8> {
    let mut bytes = numerator.to_le_bytes().to_vec();
    bytes.extend_from_slice(&denominator.to_le_bytes());
    bytes
}

fn jpeg_with_app1(exif: &[u8]) -> Vec<u8> {
    let mut segment = b"Exif\0\0".to_vec();
    segment.extend_from_slice(exif);
    let length = (segment.len() + 2) as u16;
    let mut out = vec![0xFF, 0xD8, 0xFF, 0xE1];
    out.extend_from_slice(&length.to_be_bytes());
    out.extend_from_slice(&segment);
    out.extend_from_slice(&[0xFF, 0xD9]);
    out
}

fn icc_profile(description: &str) -> Vec<u8> {
    let text = description.as_bytes();
    let tag_size = 12 + text.len() + 1;
    let total = 144 + tag_size;
    let mut profile = vec![0u8; total];
    profile[0..4].copy_from_slice(&(total as u32).to_be_bytes());
    profile[8..12].copy_from_slice(b"\x02\x10\x00\x00");
    profile[12..16].copy_from_slice(b"mntr");
    profile[16..20].copy_from_slice(b"RGB ");
    profile[36..40].copy_from_slice(b"acsp");
    profile[128..132].copy_from_slice(&1u32.to_be_bytes());
    profile[132..136].copy_from_slice(b"desc");
    profile[136..140].copy_from_slice(&144u32.to_be_bytes());
    profile[140..144].copy_from_slice(&(tag_size as u32).to_be_bytes());
    profile[144..148].copy_from_slice(b"desc");
    profile[152..156].copy_from_slice(&(text.len() as u32 + 1).to_be_bytes());
    profile[156..156 + text.len()].copy_from_slice(text);
    profile
}

fn irb(resource: u16, payload: &[u8]) -> Vec<u8> {
    let mut out = b"8BIM".to_vec();
    out.extend_from_slice(&resource.to_be_bytes());
    out.extend_from_slice(&[0, 0]); // empty name, padded
    out.extend_from_slice(&(payload.len() as u32).to_be_bytes());
    out.extend_from_slice(payload);
    if payload.len() & 1 == 1 {
        out.push(0);
    }
    out
}

fn iptc_bytes() -> Vec<u8> {
    let mut out = Vec::new();
    for (dataset, value) in [(0x50u8, "Jane Doe"), (0x78, "A caption")] {
        out.push(0x1C);
        out.push(2);
        out.push(dataset);
        out.extend_from_slice(&(value.len() as u16).to_be_bytes());
        out.extend_from_slice(value.as_bytes());
    }
    out
}

const XMP: &str = r#"<x:xmpmeta xmlns:x="adobe:ns:meta/">
 <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
  <rdf:Description
    xmlns:tiff="http://ns.adobe.com/tiff/1.0/"
    xmlns:dc="http://purl.org/dc/elements/1.1/"
    xmlns:xmp="http://ns.adobe.com/xap/1.0/"
    tiff:Orientation="8"
    xmp:Rating="4">
   <dc:creator><rdf:Seq><rdf:li>Jane Doe</rdf:li></rdf:Seq></dc:creator>
   <dc:title><rdf:Alt><rdf:li xml:lang="x-default">Harbour</rdf:li></rdf:Alt></dc:title>
  </rdf:Description>
 </rdf:RDF>
</x:xmpmeta>"#;

#[test]
fn reads_exif_orientation_and_camera_facts_from_a_tiff() {
    let tiff = tiff_with(
        vec![
            (0x0112, 3, 6u16.to_le_bytes().to_vec()),
            (0x010F, 2, ascii("Nikon")),
            (0x0110, 2, ascii("D850")),
        ],
        vec![
            (0x829A, 5, rational(1, 250)),
            (0x829D, 5, rational(28, 10)),
            (0x8827, 3, 400u16.to_le_bytes().to_vec()),
            (0x9003, 2, ascii("2026:12:09 12:00:00")),
        ],
    );

    let metadata = parse_bytes(&tiff);
    let exif = metadata.exif.as_ref().expect("EXIF was found");
    assert_eq!(exif.orientation, Some(6));
    let row = |name: &str| {
        exif.rows
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, value)| value.clone())
    };
    assert_eq!(row("Make").as_deref(), Some("Nikon"));
    assert_eq!(row("Model").as_deref(), Some("D850"));
    assert_eq!(row("ISO").as_deref(), Some("400"));
    assert_eq!(row("Exposure").as_deref(), Some("1/250"));
    assert_eq!(row("Aperture").as_deref(), Some("f/2.8"));

    assert_eq!(metadata.orientation(&Settings::default()), 6);
    // EXIF off and this fixture has no XMP -> default orientation 1 (drawn plainly).
    let without = Settings {
        exif: false,
        ..Settings::default()
    };
    assert_eq!(metadata.orientation(&without), 1);
}

#[test]
fn a_jpeg_segment_carries_the_same_blocks() {
    let mut exif = tiff_with(vec![(0x0112, 3, 8u16.to_le_bytes().to_vec())], vec![]);
    exif.extend_from_slice(&[]);
    let jpeg = jpeg_with_app1(&exif);
    let metadata = parse_bytes(&jpeg);
    assert_eq!(
        metadata.exif.as_ref().and_then(|exif| exif.orientation),
        Some(8)
    );
}

#[test]
fn xmp_supplies_the_orientation_only_when_exif_is_off() {
    let mut xmp = XMP.as_bytes().to_vec();
    xmp.push(0);
    let tiff = tiff_with(
        vec![(0x0112, 3, 3u16.to_le_bytes().to_vec()), (0x02BC, 1, xmp)],
        vec![],
    );
    let metadata = parse_bytes(&tiff);

    assert_eq!(metadata.orientation(&Settings::default()), 3);
    let xmp_only = Settings {
        exif: false,
        xmp: true,
        ..Settings::default()
    };
    assert_eq!(metadata.orientation(&xmp_only), 8);

    let xmp = metadata.xmp.expect("XMP was found");
    assert!(xmp
        .rows
        .iter()
        .any(|(name, value)| name == "Creator" && value == "Jane Doe"));
    assert!(xmp
        .rows
        .iter()
        .any(|(name, value)| name == "Rating" && value == "4"));
}

#[test]
fn iptc_comes_out_of_the_photoshop_resource_block() {
    let block = irb(0x0404, &iptc_bytes());
    let tiff = tiff_with(vec![(0x8649, 7, block)], vec![]);
    let metadata = parse_bytes(&tiff);

    let iptc = metadata.iptc.as_ref().expect("IPTC was found");
    assert_eq!(
        iptc.rows.clone(),
        vec![
            ("By-line".to_string(), "Jane Doe".to_string()),
            ("Caption".to_string(), "A caption".to_string()),
        ]
    );

    let off = metadata.details(&Settings::default());
    assert!(off.iter().all(|section| section.title != "IPTC"));
    let on = metadata.details(&Settings {
        iptc: true,
        ..Settings::default()
    });
    assert!(on.iter().any(|section| section.title == "IPTC"));
}

#[test]
fn an_icc_profile_is_named_from_its_own_description() {
    let profile = icc_profile("Adobe RGB (1998)");
    let tiff = tiff_with(vec![(0x8773, 7, profile.clone())], vec![]);
    let metadata = parse_bytes(&tiff);

    let icc = metadata.icc.as_ref().expect("ICC was found");
    assert_eq!(icc.bytes.as_slice(), profile.as_slice());
    assert!(icc
        .rows
        .iter()
        .any(|(name, value)| name == "Description" && value == "Adobe RGB (1998)"));
    assert_eq!(metadata.icc_profile(&Settings::default()), None);
    let on = Settings {
        icc: true,
        ..Settings::default()
    };
    assert_eq!(metadata.icc_profile(&on), Some(profile.as_slice()));
}

#[test]
fn a_c2pa_box_is_noticed_and_not_called_verified() {
    let mut boxed = (28u32).to_be_bytes().to_vec();
    boxed.extend_from_slice(b"jumb");
    boxed.extend_from_slice(b"c2pa.actions");
    boxed.extend_from_slice(b"c2pa.hash.data");
    let tiff = tiff_with(vec![(0x010F, 2, ascii("Canon"))], vec![]);
    let mut file = tiff;
    file.extend_from_slice(&boxed);

    let metadata = parse_bytes(&file);
    let c2pa = metadata.c2pa.expect("C2PA was noticed");
    assert!(c2pa
        .rows
        .iter()
        .any(|(name, value)| name == "Verified" && value.starts_with("no")));
    assert!(c2pa
        .rows
        .iter()
        .any(|(name, value)| name == "Assertions" && value.contains("c2pa.hash")));
}

#[test]
fn maker_notes_are_summarized_not_interpreted() {
    let notes = vec![0x4Eu8; 40];
    let tiff = tiff_with(vec![(0x010F, 2, ascii("SONY"))], vec![(0x927C, 7, notes)]);
    let metadata = parse_bytes(&tiff);
    let maker = metadata.maker_notes.expect("MakerNotes were found");
    assert_eq!(
        maker.rows,
        vec![
            ("Maker".to_string(), "SONY".to_string()),
            ("Bytes".to_string(), "40".to_string()),
        ]
    );
}

#[test]
fn orientation_is_a_rearrangement_of_the_same_samples() {
    // 2x3 BGRA fixture: one distinct blue value per pixel (`index * 10`).
    let pixels: Vec<u8> = (0u8..6)
        .flat_map(|index| [index * 10, index * 10 + 1, index * 10 + 2, 255])
        .collect();
    let at = |buffer: &[u8], x: u32, y: u32, width: u32| {
        let offset = ((y * width + x) * 4) as usize;
        (buffer[offset], buffer[offset + 1])
    };

    // Orientation 1: identity.
    let (out, w, h) = orient_bgra(pixels.clone(), 2, 3, 1);
    assert_eq!((w, h), (2, 3));
    assert_eq!(at(&out, 1, 2, 2), at(&pixels, 1, 2, 2));

    // EXIF 6: quarter clockwise -> 3x2; source bottom-left becomes new top-left.
    let (out, w, h) = orient_bgra(pixels.clone(), 2, 3, 6);
    assert_eq!((w, h), (3, 2));
    assert_eq!(at(&out, 0, 0, 3), at(&pixels, 0, 2, 2));
    assert_eq!(at(&out, 2, 0, 3), at(&pixels, 0, 0, 2));

    // EXIF 8: quarter counter-clockwise -> 3x2; source top-right becomes new top-left.
    let (out, w, h) = orient_bgra(pixels.clone(), 2, 3, 8);
    assert_eq!((w, h), (3, 2));
    assert_eq!(at(&out, 0, 0, 3), at(&pixels, 1, 0, 2));

    // EXIF 2: horizontal mirror.
    let (out, w, h) = orient_bgra(pixels.clone(), 2, 3, 2);
    assert_eq!((w, h), (2, 3));
    assert_eq!(at(&out, 0, 0, 2), at(&pixels, 1, 0, 2));

    // EXIF 3: 180-degree rotation.
    let (out, _, _) = orient_bgra(pixels.clone(), 2, 3, 3);
    assert_eq!(at(&out, 0, 0, 2), at(&pixels, 1, 2, 2));

    // EXIF 5: main-diagonal transpose -> 3x2.
    let (out, w, h) = orient_bgra(pixels.clone(), 2, 3, 5);
    assert_eq!((w, h), (3, 2));
    assert_eq!(at(&out, 0, 0, 3), at(&pixels, 0, 0, 2));
    assert_eq!(at(&out, 2, 0, 3), at(&pixels, 0, 2, 2));

    // INVARIANT: every orientation is a permutation; blue values (distinct per pixel) keep the
    // same multiset.
    for orientation in 1..=8 {
        let (out, _, _) = orient_bgra(pixels.clone(), 2, 3, orientation);
        let mut before: Vec<u8> = pixels.as_chunks::<4>().0.iter().map(|p| p[0]).collect();
        let mut after: Vec<u8> = out.as_chunks::<4>().0.iter().map(|p| p[0]).collect();
        before.sort();
        after.sort();
        assert_eq!(before, after, "orientation {orientation}");
    }

    // CONTRACT: `oriented_size` matches `orient_bgra` output dimensions for all 1..=8.
    for orientation in 1..=8 {
        let (_, w, h) = orient_bgra(pixels.clone(), 2, 3, orientation);
        assert_eq!(
            (w, h),
            oriented_size(2, 3, orientation),
            "orientation {orientation}"
        );
    }
}

#[test]
fn a_frame_of_nothing_is_recognized() {
    assert!(is_black(&[0, 0, 0, 255, 0, 0, 0, 255]));
    assert!(!is_black(&[0, 0, 0, 255, 1, 0, 0, 255]));
    assert!(!is_black(&[]));
}

#[test]
fn the_details_card_lists_only_the_families_that_are_on() {
    let xmp = XMP.as_bytes().to_vec();
    let tiff = tiff_with(
        vec![
            (0x010F, 2, ascii("Canon")),
            (0x02BC, 1, xmp),
            (0x8649, 7, irb(0x0404, &iptc_bytes())),
            (0x8773, 7, icc_profile("sRGB")),
        ],
        vec![],
    );
    let metadata = parse_bytes(&tiff);

    let titles = |settings: &Settings| -> Vec<&'static str> {
        metadata
            .details(settings)
            .into_iter()
            .map(|section| section.title)
            .collect()
    };

    assert_eq!(titles(&Settings::default()), vec!["EXIF"]);
    assert_eq!(
        titles(&Settings {
            exif: true,
            iptc: true,
            xmp: true,
            icc: true,
            ..Settings::default()
        }),
        vec!["EXIF", "IPTC", "XMP", "ICC Profile"]
    );
}

#[test]
fn file_facts_are_the_general_ones() {
    let folder = std::env::temp_dir().join("rhp-metadata-facts");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("picture.nef");
    std::fs::write(&path, b"not really a raw").expect("a written file");

    let facts = FileFacts::read(&path).with_picture_size(Some((640, 480)));
    let row = |name: &str| {
        facts
            .rows
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, value)| value.clone())
    };
    assert_eq!(row("Name").as_deref(), Some("picture.nef"));
    assert_eq!(row("Type").as_deref(), Some("NEF"));
    assert_eq!(row("Resolution").as_deref(), Some("640 × 480"));
    assert!(row("Size").is_some());
}

/// CONTRACT: `clear_compact_facts` (called by `src/app/away_flush.rs::flush_the_caches`) drops
/// `COMPACT_FACTS`; the next caption misses and re-reads the file.
#[test]
fn clearing_the_compact_facts_gives_the_caption_memo_back() {
    let key = crate::formats::head::key(std::path::Path::new("cleared-facts.jpg"));
    COMPACT_FACTS.lock().expect("compact facts").insert(
        key.clone(),
        CompactFacts {
            exif: Some("held".to_string()),
            pixel_format: None,
            extended: Vec::new(),
        },
    );
    assert!(COMPACT_FACTS
        .lock()
        .expect("compact facts")
        .get(&key)
        .is_some());

    clear_compact_facts();

    assert!(
        COMPACT_FACTS
            .lock()
            .expect("compact facts")
            .get(&key)
            .is_none(),
        "the caption memo is empty after the away flush"
    );
}

/// Parse bytes like `read` for the JPEG/TIFF/PNG heads these tests build (dispatch plus
/// `scan_for_embedded`), without filesystem or `COMPACT_FACTS`.
fn parse_bytes(data: &[u8]) -> Metadata {
    let mut metadata = Metadata::default();
    if data.starts_with(&[0xFF, 0xD8]) {
        parse_jpeg(data, &mut metadata);
    } else if data.starts_with(b"II") || data.starts_with(b"MM") {
        parse_tiff(data, &mut metadata);
    } else if data.starts_with(&[0x89, b'P', b'N', b'G']) {
        parse_png(data, &mut metadata);
    }
    scan_for_embedded(data, &mut metadata);
    metadata
}
