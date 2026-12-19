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
    // sprmPJc center, sprmPFPageBreakBefore, sprmPDxaLeft 360, sprmPDyaAfter 120,
    // sprmPDyaLine 360 with multiple=1.
    let paragraph = [
        0x61, 0x24, 0x01, // sprmPJc center
        0x07, 0x24, 0x01, // pageBreakBefore
        0x5E, 0x84, 0x68, 0x01, // left indent 360 twips
        0x14, 0xA4, 0x78, 0x00, // spacing after 120 twips
        0x12, 0x64, 0x68, 0x01, 0x01, 0x00, // line spacing 360/240 * 1
    ];
    let mut props = ParagraphProps::default();
    apply_paragraph_sprms(&mut props, &paragraph);
    assert_eq!(props.jc, 1);
    assert!(props.page_break_before);
    assert_eq!(props.indent_left, 360);
    assert_eq!(props.after, 120);
    assert_eq!(props.line_spacing, Some((360, 1)));

    // Bold on, italic off, size 28, Tahoma (font index 3), picture at Data offset
    // 45424; then a toggle of bold relative to the current value.
    let mut characters = CharProps::default();
    apply_char_sprms(
        &mut characters,
        &[
            0x35, 0x08, 0x01, // bold on
            0x36, 0x08, 0x00, // italic off
            0x43, 0x4A, 0x1C, 0x00, // size 14pt
            0x4F, 0x4A, 0x03, 0x00, // Tahoma
            0x03, 0x6A, 0x70, 0xB1, 0x00, 0x00, // picture offset 0xB170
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
    // Special length form: cb == 0, second byte is the 16-bit word count.
    let mut page = [0u8; FKP_SIZE];
    page[10] = 0;
    page[11] = 3; // 6 bytes: istd 5 + grpprl `35 08 01`
    page[12] = 5;
    page[13] = 0;
    page[14] = 0x35;
    page[15] = 0x08;
    page[16] = 0x01;
    let (istd, grpprl) = papx_in_fkp(&page, 10).expect("a PAPX");
    assert_eq!(istd, 5);
    assert_eq!(grpprl, [0x35, 0x08, 0x01, 0x00]);

    // Ordinary form: cb is the number of 2-byte words after the length byte, minus one.
    let mut page = [0u8; FKP_SIZE];
    page[20] = 4; // 2*4-1 = 7 bytes: istd 0 + 5 bytes of grpprl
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
    let mut plc = Vec::new();
    for cp in [0u32, 2, 4] {
        plc.extend_from_slice(&cp.to_le_bytes());
    }
    // Piece 0: cp 0..2, compressed at byte 100.
    plc.extend_from_slice(&0u16.to_le_bytes());
    plc.extend_from_slice(&((100u32 * 2) | 0x4000_0000).to_le_bytes());
    plc.extend_from_slice(&0u16.to_le_bytes());
    // Piece 1: cp 2..4, UTF-16 at byte 200.
    plc.extend_from_slice(&0u16.to_le_bytes());
    plc.extend_from_slice(&200u32.to_le_bytes());
    plc.extend_from_slice(&0u16.to_le_bytes());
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
    let mut png = vec![0u8; 24];
    png[..8].copy_from_slice(b"\x89PNG\r\n\x1a\n");
    png[16..20].copy_from_slice(&189u32.to_be_bytes());
    png[20..24].copy_from_slice(&193u32.to_be_bytes());
    assert_eq!(image_dimensions(&png, "png"), Some((189, 193)));

    let mut gif = vec![0u8; 10];
    gif[..6].copy_from_slice(b"GIF89a");
    gif[6..8].copy_from_slice(&32u16.to_le_bytes());
    gif[8..10].copy_from_slice(&48u16.to_le_bytes());
    assert_eq!(image_dimensions(&gif, "gif"), Some((32, 48)));

    // SOI, then a baseline SOF0 frame header saying 20x10.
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

/// A tiny compound file holding a Word97 FIB, one compressed text piece and two empty
/// property tables: enough to exercise the OLE reader, FIB/CLX and the minimal `.docx`
/// writer end to end.
fn minimal_ole_doc() -> Vec<u8> {
    const SECTOR: usize = 512;
    const END: u32 = 0xFFFF_FFFE;
    const FREE: u32 = 0xFFFF_FFFF;

    // Header (sector 0 at file offset 0), FAT at sector 0, directory at sector 1,
    // WordDocument at sectors 2..9, 1Table at sectors 10..17.
    let mut file = vec![0u8; 19 * SECTOR];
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

    // FAT.
    let mut fat = vec![FREE; 128];
    fat[0] = 0xFFFF_FFFD; // FATSECT
    fat[1] = END; // directory
    for (sector, entry) in fat.iter_mut().enumerate().take(10).skip(2) {
        *entry = if sector == 9 { END } else { sector as u32 + 1 };
    }
    for (sector, entry) in fat.iter_mut().enumerate().take(18).skip(10) {
        *entry = if sector == 17 { END } else { sector as u32 + 1 };
    }
    for (index, &value) in fat.iter().enumerate() {
        put_u32(&mut file, SECTOR + index * 4, value);
    }

    // Directory entries at sector 1: root, WordDocument, 1Table.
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

    // WordDocument stream: FIB, one compressed text piece at 2048.
    let word_at = 3 * SECTOR; // stream offset 0 -> sector 2 -> file offset 3*512
    let text = b"Hello\rWorld\r";
    let word = &mut file[word_at..word_at + 4096];
    put_u16(word, 0, WORD_IDENT);
    put_u16(word, 2, 0x00C1);
    put_u16(word, 10, F_WHICH_TBL_STM);
    put_u32(word, 24, 2048);
    put_u32(word, 28, 2048 + text.len() as u32);
    put_u16(word, 32, 14); // csw
    put_u16(word, 62, 22); // cslw
    put_u32(word, 64 + 3 * 4, text.len() as u32); // ccpText
    put_u32(word, 64 + 4 * 4, 0); // ccpFtn
    put_u32(word, 64 + 5 * 4, 0); // ccpHdd
    put_u16(word, 152, 183); // cbRgFcLcb
    put_u32(word, 154 + FIB_PAIR_CLX * 8, 0);
    put_u32(word, 154 + FIB_PAIR_CLX * 8 + 4, 21);
    word[2048..2048 + text.len()].copy_from_slice(text);

    // 1Table: one-piece CLX for cp 0..len at compressed fc 2048.
    let table_at = 11 * SECTOR; // stream offset 0 -> sector 10 -> file offset 11*512
    let table = &mut file[table_at..table_at + 4096];
    let mut clx = vec![0x02u8];
    clx.extend_from_slice(&16u32.to_le_bytes());
    clx.extend_from_slice(&0u32.to_le_bytes());
    clx.extend_from_slice(&(text.len() as u32).to_le_bytes());
    clx.extend_from_slice(&0u16.to_le_bytes());
    clx.extend_from_slice(&((2048u32 * 2) | 0x4000_0000).to_le_bytes());
    clx.extend_from_slice(&0u16.to_le_bytes());
    table[..clx.len()].copy_from_slice(&clx);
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
    // Break the CLX tag in the table stream.
    corrupt[11 * 512] = 0xFF;
    let source = folder.join("corrupt.doc");
    std::fs::write(&source, corrupt).expect("a doc file");
    assert!(!to_minimal_docx(&source, &folder.join("out2.docx")));
    let _ = std::fs::remove_dir_all(&folder);
}
