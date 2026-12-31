use super::*;
use std::io::Read;

#[test]
fn windows_1252_maps_the_high_range() {
    assert_eq!(windows_1252(b'A'), 'A');
    assert_eq!(windows_1252(0x80), '\u{20AC}');
    assert_eq!(windows_1252(0x93), '\u{201C}');
    assert_eq!(windows_1252(0x94), '\u{201D}');
}

#[test]
fn sprms_carry_paragraph_and_character_properties() {
    // Paragraph sprms: sprmPJc 0x2461 jc=1; page-break-before 0x2407 = 1; indent-left 0x845E
    // 360 twips; spacing-after 0xA414 120 twips; sprmPDyaLine 0x6412 dya=360, mult=1 (auto
    // multiple = 360/240 * 1).
    let paragraph = [
        0x61, 0x24, 0x01, // sprmPJc 0x2461 jc=1 center
        0x07, 0x24, 0x01, // page-break-before 0x2407 = 1
        0x5E, 0x84, 0x68, 0x01, // indent-left 0x845E 360 twips
        0x14, 0xA4, 0x78, 0x00, // spacing-after 0xA414 120 twips
        0x12, 0x64, 0x68, 0x01, 0x01, 0x00, // sprmPDyaLine 0x6412 dya=360 mult=1
    ];
    let mut props = ParagraphProps::default();
    apply_paragraph_sprms(&mut props, &paragraph);
    assert_eq!(props.jc, 1);
    assert!(props.page_break_before);
    assert_eq!(props.indent_left, 360);
    assert_eq!(props.after, 120);
    assert_eq!(props.line_spacing, Some((360, 1)));

    // Char sprms: bold on (0x0835 operand 1), italic off (0x0836 operand 0), sprmCHps (0x4A43)
    // 28 half-points = 14 pt, sprmCRgFtc0 (0x4A4F) font index 3, sprmCPicLocation (0x6A03)
    // Data-stream offset 0xB170 (45424); then bold toggle (operand 0x81).
    let mut characters = CharProps::default();
    apply_char_sprms(
        &mut characters,
        &[
            0x35, 0x08, 0x01, // sprmCFBold 0x0835 -> true
            0x36, 0x08, 0x00, // sprmCFItalic 0x0836 -> false
            0x43, 0x4A, 0x1C, 0x00, // sprmCHps 0x4A43 -> 28 half-points (14 pt)
            0x4F, 0x4A, 0x03, 0x00, // sprmCRgFtc0 0x4A4F -> font index 3
            0x03, 0x6A, 0x70, 0xB1, 0x00, 0x00, // sprmCPicLocation 0x6A03 -> 0xB170
        ],
    );
    assert!(characters.bold);
    assert!(!characters.italic);
    assert_eq!(characters.size, 28);
    assert_eq!(characters.font, Some(3));
    assert_eq!(characters.picture, Some(0xB170));

    apply_char_sprms(&mut characters, &[0x35, 0x08, 0x81]);
    assert!(!characters.bold, "0x81 toggles the current value");
}

#[test]
fn a_papx_in_fkp_reads_both_length_forms() {
    // Special form: cb == 0, next byte is the count of 16-bit words (3 -> 6-byte body at +2:
    // u16 istd=5 + 4-byte grpprl).
    let mut page = [0u8; FKP_SIZE];
    page[10] = 0;
    page[11] = 3; // 6 bytes: istd 5 + grpprl 35 08 01 00
    page[12] = 5;
    page[13] = 0;
    page[14] = 0x35;
    page[15] = 0x08;
    page[16] = 0x01;
    let (istd, grpprl) = papx_in_fkp(&page, 10).expect("a PAPX");
    assert_eq!(istd, 5);
    assert_eq!(grpprl, [0x35, 0x08, 0x01, 0x00]);

    // Ordinary form: cb > 0 -> body at +1 with len = 2*cb - 1 (u16 istd + grpprl).
    let mut page = [0u8; FKP_SIZE];
    page[20] = 4; // 2*4-1 = 7 bytes: istd 0 + 5-byte grpprl
    page[21] = 0;
    page[22] = 0;
    page[23] = 0x05;
    page[24] = 0x24;
    page[25] = 0x01;
    page[26] = 0xAA;
    page[27] = 0xBB;
    let (istd, grpprl) = papx_in_fkp(&page, 20).expect("a PAPX");
    assert_eq!(istd, 0);
    assert_eq!(grpprl, [0x05, 0x24, 0x01, 0xAA, 0xBB]);
}

#[test]
fn clx_piece_table_yields_compressed_and_utf16_pieces() {
    // PlcPcd layout: 3 CPs (0,2,4) then 2 PCDs of u16 + fcCompressed u32 + u16.
    let mut plc = Vec::new();
    for cp in [0u32, 2, 4] {
        plc.extend_from_slice(&cp.to_le_bytes());
    }
    // Piece 0: cp 0..2, compressed at byte 100 (stored word = (100 << 1) | 0x4000_0000).
    plc.extend_from_slice(&0u16.to_le_bytes());
    plc.extend_from_slice(&((100u32 * 2) | 0x4000_0000).to_le_bytes());
    plc.extend_from_slice(&0u16.to_le_bytes());
    // Piece 1: cp 2..4, UTF-16 (bit 30 clear) at byte 200.
    plc.extend_from_slice(&0u16.to_le_bytes());
    plc.extend_from_slice(&200u32.to_le_bytes());
    plc.extend_from_slice(&0u16.to_le_bytes());
    // Prc first (clxt 0x01, cbGrpprl=2, 2 junk bytes), then Pcdt (clxt 0x02 + u32 lcb + PlcPcd).
    let mut clx = vec![0x01, 0x02, 0x00, 0xAA, 0xBB, 0x02];
    clx.extend_from_slice(&(plc.len() as u32).to_le_bytes());
    clx.extend_from_slice(&plc);

    let pieces = parse_clx(&clx).expect("parsed pieces");
    assert_eq!(pieces.len(), 2);
    assert!(pieces[0].compressed);
    assert_eq!(pieces[0].fc, 100);
    assert!(!pieces[1].compressed);
    assert_eq!(pieces[1].fc, 200);
    assert_eq!(pieces[1].cp_start, 2);
    assert_eq!(pieces[1].cp_end, 4);
}

#[test]
fn image_dimensions_read_png_gif_and_jpeg_headers() {
    // PNG: 24 bytes, signature at 0..8, BE width 189 at 16..20, BE height 193 at 20..24.
    let mut png = vec![0u8; 24];
    png[..8].copy_from_slice(b"\x89PNG\r\n\x1a\n");
    png[16..20].copy_from_slice(&189u32.to_be_bytes());
    png[20..24].copy_from_slice(&193u32.to_be_bytes());
    assert_eq!(image_dimensions(&png, "png"), Some((189, 193)));

    // GIF89a: LE width 32 at 6..8, LE height 48 at 8..10.
    let mut gif = vec![0u8; 10];
    gif[..6].copy_from_slice(b"GIF89a");
    gif[6..8].copy_from_slice(&32u16.to_le_bytes());
    gif[8..10].copy_from_slice(&48u16.to_le_bytes());
    assert_eq!(image_dimensions(&gif, "gif"), Some((32, 48)));

    // SOF0 segment (FF C0 at bytes 2..4, length 11): precision 8 at byte 6, BE height 20 at
    // 7..9, BE width 10 at 9..11; image_dimensions returns (width, height) = (10, 20).
    let jpeg = [
        0xFF, 0xD8, 0xFF, 0xC0, 0x00, 0x0B, 0x08, 0x00, 0x14, 0x00, 0x0A, 0x01, 0x01, 0x11, 0x00,
    ];
    assert_eq!(image_dimensions(&jpeg, "jpg"), Some((10, 20)));
}

fn put_u16(buffer: &mut [u8], offset: usize, value: u16) {
    buffer[offset..offset + 2].copy_from_slice(&value.to_le_bytes());
}

fn put_u32(buffer: &mut [u8], offset: usize, value: u32) {
    buffer[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
}

fn minimal_ole_doc() -> Vec<u8> {
    minimal_ole_doc_with_text(b"Hello\rWorld\r")
}

/// Minimal CFB `.doc` fixture: header + FAT sector 0 + directory sector 1 + WordDocument
/// (sectors 2..9) + 1Table (sectors 10..17) + Data (sectors 18..25), holding a Word97 FIB, one
/// compressed text piece (1 cp1252 byte/CP, decoded control bytes reach `finish_paragraph`)
/// with no styles/PAPX/CHPX content, and one inline PNG picture at Data offset 0. Exercises
/// CompoundFile, FIB/CLX, `picture_at` and `to_minimal_docx`.
fn minimal_ole_doc_with_text(text: &[u8]) -> Vec<u8> {
    const SECTOR: usize = 512;
    const END: u32 = 0xFFFF_FFFE;
    const FREE: u32 = 0xFFFF_FFFF;

    // CFB header occupies bytes 0..512; sector 0 = FAT, sector 1 = directory, sectors 2..9 =
    // WordDocument (4096 B), sectors 10..17 = 1Table (4096 B), sectors 18..25 = Data (4096 B);
    // total 512 + 26*512 bytes.
    let mut file = vec![0u8; 27 * SECTOR];
    file[..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    put_u16(&mut file, 24, 0x003E);
    put_u16(&mut file, 26, 3);
    put_u16(&mut file, 28, 0xFFFE);
    put_u16(&mut file, 30, 9);
    put_u16(&mut file, 32, 6);
    put_u32(&mut file, 40, 0);
    put_u32(&mut file, 44, 1); // FAT sectors
    put_u32(&mut file, 48, 1); // first directory sector
    put_u32(&mut file, 56, 4096); // mini cutoff
    put_u32(&mut file, 60, END); // no mini FAT
    put_u32(&mut file, 64, 0);
    put_u32(&mut file, 68, END); // no DIFAT chain
    put_u32(&mut file, 72, 0);
    for index in 0..109 {
        put_u32(&mut file, 76 + index * 4, if index == 0 { 0 } else { FREE });
    }

    // FAT (sector 0): entry 0 = FATSECT, entry 1 = directory end-of-chain, chains 2..9,
    // 10..17 and 18..25; remaining entries FREE.
    let mut fat = vec![FREE; 128];
    fat[0] = 0xFFFF_FFFD; // FATSECT
    fat[1] = END; // directory
    for (sector, entry) in fat.iter_mut().enumerate().take(10).skip(2) {
        *entry = if sector == 9 { END } else { sector as u32 + 1 };
    }
    for (sector, entry) in fat.iter_mut().enumerate().take(18).skip(10) {
        *entry = if sector == 17 { END } else { sector as u32 + 1 };
    }
    for (sector, entry) in fat.iter_mut().enumerate().take(26).skip(18) {
        *entry = if sector == 25 { END } else { sector as u32 + 1 };
    }
    for (index, &value) in fat.iter().enumerate() {
        put_u32(&mut file, SECTOR + index * 4, value);
    }

    // Directory (sector 1 at file offset 1024): slot 0 root, 1 WordDocument (start sector 2,
    // 4096 B), 2 1Table (start sector 10, 4096 B), 3 Data (start sector 18, 4096 B).
    let dir = 2 * SECTOR;
    let mut entry = |slot: usize, name: &str, kind: u8, start: u32, size: u32| {
        let base = dir + slot * 128;
        let units: Vec<u16> = name.encode_utf16().chain([0]).collect();
        for (index, unit) in units.iter().enumerate() {
            put_u16(&mut file, base + index * 2, *unit);
        }
        put_u16(&mut file, base + 64, (units.len() * 2) as u16);
        file[base + 66] = kind;
        put_u32(&mut file, base + 116, start);
        put_u32(&mut file, base + 120, size);
    };
    entry(0, "Root Entry", 5, END, 0);
    entry(1, "WordDocument", 2, 2, 4096);
    entry(2, "1Table", 2, 10, 4096);
    entry(3, "Data", 2, 18, 4096);

    // WordDocument stream at sector 2 (file offset 3*512 = header + 2 sectors): FIB at stream
    // offset 0, compressed text at 2048.
    let word_at = 3 * SECTOR; // header(512) + sectors 0..2 => sector 2 starts at 3*512
    let word = &mut file[word_at..word_at + 4096];
    put_u16(word, 0, WORD_IDENT);
    put_u16(word, 2, 0x00C1);
    put_u16(word, 10, F_WHICH_TBL_STM); // flags: fWhichTblStm -> 1Table
    put_u32(word, 24, 2048); // fcMin
    put_u32(word, 28, 2048 + text.len() as u32); // fcMac
    put_u16(word, 32, 14); // csw: 14 u16s
    put_u16(word, 62, 22); // cslw: 22 u32s at 64..152
    put_u32(word, 64 + 3 * 4, text.len() as u32); // ccpText = rgLw97[3]
    put_u32(word, 64 + 4 * 4, 0); // ccpFtn = rgLw97[4]
    put_u32(word, 64 + 5 * 4, 0); // ccpHdd = rgLw97[5]
    put_u16(word, 152, 183); // cbRgFcLcb at 34 + 28 + 2 + 88 = 152
    put_u32(word, 154 + FIB_PAIR_CLX * 8, 0); // FIB pair 33 (Clx) fc = 0
    put_u32(word, 154 + FIB_PAIR_CLX * 8 + 4, 21); // Clx lcb = 21 bytes
    word[2048..2048 + text.len()].copy_from_slice(text);

    // 1Table stream at sector 10 (file offset 11*512): Pcdt CLX, 1 piece, cp 0..len,
    // compressed fc 2048 (stored word = (2048 << 1) | 0x4000_0000).
    let table_at = 11 * SECTOR; // header(512) + sectors 0..10 => sector 10 starts at 11*512
    let table = &mut file[table_at..table_at + 4096];
    let mut clx = vec![0x02u8];
    clx.extend_from_slice(&16u32.to_le_bytes());
    clx.extend_from_slice(&0u32.to_le_bytes());
    clx.extend_from_slice(&(text.len() as u32).to_le_bytes());
    clx.extend_from_slice(&0u16.to_le_bytes());
    clx.extend_from_slice(&((2048u32 * 2) | 0x4000_0000).to_le_bytes());
    clx.extend_from_slice(&0u16.to_le_bytes());
    table[..clx.len()].copy_from_slice(&clx);

    // Data stream at sector 18 (file offset 19*512): PICF-wrapped inline PNG at offset 0.
    // PICF header: lcb 101, cbHeader 8, mm 0; FBSE record 0xF007 with payload 85 (16..101) and
    // cbName 0 at payload+33 (byte 49); inline BLIP at 52..101: 0xF01E png, instance 0x6E0,
    // length 41 = 17-byte UID+tag skip + 24-byte PNG stub whose BE IHDR width/height are 2.
    let data_at = 19 * SECTOR; // header(512) + sectors 0..18 => sector 18 starts at 19*512
    let data = &mut file[data_at..data_at + 4096];
    put_u32(data, 0, 101);
    put_u16(data, 4, 8);
    put_u16(data, 6, 0);
    put_u16(data, 8, 0);
    put_u16(data, 10, 0xF007);
    put_u32(data, 12, 85);
    data[49] = 0;
    put_u16(data, 52, 0x6E00);
    put_u16(data, 54, 0xF01E);
    put_u32(data, 56, 41);
    data[77..85].copy_from_slice(b"\x89PNG\r\n\x1a\n");
    data[93..97].copy_from_slice(&2u32.to_be_bytes());
    data[97..101].copy_from_slice(&2u32.to_be_bytes());
    file
}

#[test]
fn reads_a_minimal_ole_document_into_a_minimal_docx() {
    let folder = std::env::temp_dir().join(format!(
        "rust-hover-preview-office-condense-legacy-unit-{}",
        std::process::id()
    ));
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a test folder");
    let source = folder.join("minimal.doc");
    let target = folder.join("minimal.docx");
    std::fs::write(&source, minimal_ole_doc()).expect("a doc file");

    assert!(to_minimal_docx(&source, &target));
    let mut archive =
        zip::ZipArchive::new(std::fs::File::open(&target).expect("a zip")).expect("a docx zip");
    let mut document = String::new();
    archive
        .by_name("word/document.xml")
        .expect("document part")
        .read_to_string(&mut document)
        .expect("document XML");
    assert!(document.contains("Hello"));
    assert!(document.contains("World"));
    assert!(document.contains("<w:sectPr>"));
    let _ = std::fs::remove_dir_all(&folder);
}

#[test]
fn repeated_picture_anchors_charge_the_media_budget_each_time() {
    let folder = std::env::temp_dir().join(format!(
        "rust-hover-preview-office-condense-legacy-media-{}",
        std::process::id()
    ));
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a test folder");
    let source = folder.join("media.doc");
    std::fs::write(&source, minimal_ole_doc()).expect("a doc file");
    let mut cfb = CompoundFile::open(&source).expect("a compound file");
    let styles = [Style::default()];
    let fonts: &[String] = &[];
    let papx = PapxIndex { runs: Vec::new() };
    let chpx = ChpxIndex { runs: Vec::new() };
    let mut builder = DocBuilder {
        cfb: &mut cfb,
        styles: &styles,
        fonts,
        papx: &papx,
        chpx: &chpx,
        section: SectionProps::default(),
        paragraphs: Vec::new(),
        images: Vec::new(),
        pictures: std::collections::HashMap::new(),
        media_budget: 30,
        media_used: 0,
        field_stack: Vec::new(),
        pending: Vec::new(),
        page_boundaries: 0,
        estimated_height: 0.0,
        stop_pending: false,
        done: false,
        chars_kept: 0,
        failed: false,
    };
    // Fixture picture payload is 24 bytes: the first anchor fits a 30-byte budget, and a repeat
    // on the same cached Data offset must not reuse the earlier charge.
    let first = builder.picture_at(0).expect("first picture fits");
    assert_eq!(first.bytes.len(), 24);
    assert_eq!(builder.media_used, 24);
    assert!(builder.picture_at(0).is_none());
    assert_eq!(builder.media_used, 24);
    let _ = std::fs::remove_dir_all(&folder);
}

#[test]
fn story_fields_only_rewrite_the_exact_page_instruction() {
    let chars = |text: &str| -> Vec<(char, u32)> { text.chars().map(|ch| (ch, 0)).collect() };

    let page = story_xml(&chars("\u{13} PAGE \\* MERGEFORMAT \u{14}7\u{15}"), false)
        .expect("page field renders");
    assert!(page.contains("<w:instrText xml:space=\"preserve\"> PAGE </w:instrText>"));
    assert!(page.contains("<w:t>1</w:t>"));

    let lower = story_xml(&chars("\u{13} page \u{14}3\u{15}"), false).expect("lowercase renders");
    assert!(lower.contains("<w:instrText xml:space=\"preserve\"> PAGE </w:instrText>"));

    for instruction in ["NUMPAGES", "PAGEREF _Ref1 \\h", "PAGENUM"] {
        let story = format!("\u{13}{instruction}\u{14}12\u{15}");
        let xml = story_xml(&chars(&story), false).expect("field renders");
        assert!(
            !xml.contains("instrText"),
            "{instruction} must not become a PAGE field: {xml}"
        );
        assert!(xml.contains("<w:t xml:space=\"preserve\">12</w:t>"));
    }
}

#[test]
fn utf16_surrogate_pairs_assemble_across_chunk_boundaries() {
    // U+1F600 = D83D DE00 split across two chunks: the high unit is carried in `pending` and
    // the pair is emitted once at the high unit's FC (100) when the low unit arrives.
    let mut pending = None;
    let (_, count) = decode_utf16_unit(&mut pending, 0xD83D, 100);
    assert_eq!(count, 0);
    assert_eq!(pending, Some((0xD83D, 100)));
    let (out, count) = decode_utf16_unit(&mut pending, 0xDE00, 200);
    assert_eq!(&out[..count], &[('\u{1F600}', 100)]);
    assert_eq!(pending, None);

    // A pending high followed by a non-low unit becomes U+FFFD at the high FC, then the new
    // unit decodes normally.
    let mut pending = Some((0xD83D, 10));
    let (out, count) = decode_utf16_unit(&mut pending, u16::from(b'A'), 12);
    assert_eq!(&out[..count], &[('\u{FFFD}', 10), ('A', 12)]);
    assert_eq!(pending, None);

    // A lone low surrogate emits U+FFFD at its own FC.
    let (out, count) = decode_utf16_unit(&mut pending, 0xDE00, 30);
    assert_eq!(&out[..count], &[('\u{FFFD}', 30)]);

    // A lone high surrogate at end of story flushes as U+FFFD at its own FC.
    let mut pending = Some((0xD83D, 40));
    assert_eq!(flush_pending_high(&mut pending), Some(('\u{FFFD}', 40)));
    assert_eq!(pending, None);
    assert_eq!(flush_pending_high(&mut pending), None);
}

#[test]
fn word_non_breaking_hyphen_is_not_dropped_as_a_control_char() {
    let folder = std::env::temp_dir().join(format!(
        "rust-hover-preview-office-condense-legacy-nbh-{}",
        std::process::id()
    ));
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a test folder");
    let source = folder.join("nbh.doc");
    let target = folder.join("nbh.docx");
    // cp1252 0x1E decodes to U+001E, which finish_paragraph must turn into U+2011.
    std::fs::write(&source, minimal_ole_doc_with_text(b"A\x1EB\r")).expect("a doc file");

    assert!(to_minimal_docx(&source, &target));
    let mut archive =
        zip::ZipArchive::new(std::fs::File::open(&target).expect("a zip")).expect("a docx zip");
    let mut document = String::new();
    archive
        .by_name("word/document.xml")
        .expect("document part")
        .read_to_string(&mut document)
        .expect("document XML");
    assert!(
        document.contains("A\u{2011}B"),
        "0x1E must emit U+2011: {document}"
    );
    let _ = std::fs::remove_dir_all(&folder);
}

#[test]
fn a_malformed_legacy_file_falls_back_to_the_original() {
    let folder = std::env::temp_dir().join(format!(
        "rust-hover-preview-office-condense-legacy-bad-{}",
        std::process::id()
    ));
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a test folder");
    let source = folder.join("bad.doc");
    std::fs::write(&source, b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1 truncated").expect("a file");
    assert!(!to_minimal_docx(&source, &folder.join("out.docx")));

    let mut corrupt = minimal_ole_doc();
    // Overwrite the Pcdt tag (0x02 at sector 10, file offset 11*512) with 0xFF -> parse_clx None.
    corrupt[11 * 512] = 0xFF;
    let source = folder.join("corrupt.doc");
    std::fs::write(&source, corrupt).expect("a doc file");
    assert!(!to_minimal_docx(&source, &folder.join("out2.docx")));
    let _ = std::fs::remove_dir_all(&folder);
}
