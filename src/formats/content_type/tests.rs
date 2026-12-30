use super::*;

/// Test helper: classify `content` the way a hover asks. If `detected_names` (infer +
/// `src/formats/content_type/signatures.rs::SIGNATURES`) names a format, classify `name`
/// against those names with `AppConfig::default()`; otherwise resolve the extension through
/// `kind_by_name` (`KIND_BY_NAME` / `GUARDS`), else `Content::Unknown`.
fn classified(name: &str, content: &[u8]) -> Content {
    if let Some(names) = detected_names(content) {
        return classify(Path::new(name), names, &AppConfig::default());
    }

    crate::formats::text_formats::lookup_extension(Path::new(name))
        .and_then(|extension| kind_by_name(&extension, content))
        .unwrap_or(Content::Unknown)
}

/// Test fixture: Palm OS database header plus 8 zero bytes (86 total): name at 0, 4-byte
/// type at 60, creator at 64, big-endian record count 1 at bytes 76..78.
fn palm_database(name: &str, kind: &[u8; 4], creator: &[u8; 4]) -> Vec<u8> {
    let mut header = vec![0u8; 78 + 8];
    header[..name.len()].copy_from_slice(name.as_bytes());
    header[60..64].copy_from_slice(kind);
    header[64..68].copy_from_slice(creator);
    header[76..78].copy_from_slice(&1u16.to_be_bytes());
    header
}

/// Test fixture: `palm_database` with `BOOK`/`MOBI` identifiers, plus `MOBI` appended at 86
/// (start of record 0, past the 8-byte record entry); 90 bytes total.
fn mobipocket() -> Vec<u8> {
    let mut header = palm_database("A Book", b"BOOK", b"MOBI");
    header.extend_from_slice(b"MOBI");
    header
}

/// Test fixture: zero-filled probe of `offset + magic.len()` bytes with `magic` at `offset`.
/// Used for magics inside the file front: VDI 64, APFS 32, HFS 1024, CramFS 16.
fn at_offset(offset: usize, magic: &[u8]) -> Vec<u8> {
    let mut probe = vec![0u8; offset + magic.len()];
    probe[offset..].copy_from_slice(magic);
    probe
}

/// Identical to `at_offset`; separate name for call sites whose marker sits at an offset
/// (Photo CD 2048, PICT 522, OS/2 met 2, PageMaker 110, DV 80).
fn padded(offset: usize, needle: &[u8]) -> Vec<u8> {
    let mut probe = vec![0u8; offset + needle.len()];
    probe[offset..].copy_from_slice(needle);

    probe
}

/// Test fixture for `src/formats/content_type/matchers.rs::is_declared_package`: zip local
/// file header `PK\x03\x04` at 0, stored compression 0 at 8..10, filename length 8 at
/// 26..28, extra length 0 at 28..30, `mimetype` at 30..38, `mime` at 38, then `PK\x03\x04`
/// right after the MIME so its leading `P` check matches.
fn declared_package(mime: &str) -> Vec<u8> {
    let mut probe = vec![0u8; 38];

    probe[..4].copy_from_slice(b"PK\x03\x04");
    probe[26..28].copy_from_slice(&8u16.to_le_bytes());
    probe[30..38].copy_from_slice(b"mimetype");
    probe.extend_from_slice(mime.as_bytes());
    // Next zip local-file record marker; `is_declared_package` checks only its leading
    // `P` at `38 + mime.len()`.
    probe.extend_from_slice(b"PK\x03\x04");

    probe
}

mod answers;
mod table;

/// `of_reaching_config` clones `CONFIG` under a short lock, drops the guard, then performs
/// the disk read and classification. Verify PNG bytes under a `.docx` name classify as
/// `Images` without holding `CONFIG` afterward.
#[test]
fn of_reaching_config_snapshots_config_and_classifies_without_holding_lock() {
    let dir = std::env::temp_dir().join("rhp-probe-config-snapshot-test");
    let _ = std::fs::create_dir_all(&dir);
    let path = dir.join("fake_doc.docx");
    // PNG bytes under a `.docx` name: content overrides the extension to Images.
    std::fs::write(&path, b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR").expect("write png");

    assert_eq!(
        of_reaching_config(&path),
        Content::Kind(PreviewType::Images)
    );
    assert!(
        crate::CONFIG.try_lock().is_ok(),
        "CONFIG lock must be released after of_reaching_config"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// The global exclusion list is checked before the file is opened
/// (`src/formats/content_type/probe.rs::of`, `of_with_facts`, `answer`): an excluded
/// extension answers `Foreign` regardless of bytes, while bytes still override the name for
/// extensions not excluded.
#[test]
fn an_excluded_name_is_foreign_whatever_its_bytes_say() {
    let dir = std::env::temp_dir().join("rhp-probe-exclusion-test");
    let _ = std::fs::create_dir_all(&dir);
    let png_bytes = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR";

    // A PNG under a document's name: bytes outrank the name, so it is Images normally.
    let renamed = dir.join("picture.docx");
    std::fs::write(&renamed, png_bytes).expect("write png");
    assert_eq!(
        of(&renamed, &AppConfig::default()),
        Content::Kind(PreviewType::Images),
        "without an exclusion the file's bytes say what it is"
    );

    // Excluding the name it carries outranks those bytes.
    let excluded_docx = AppConfig {
        excluded_extensions: vec!["docx".into()],
        ..AppConfig::default()
    };
    assert_eq!(of(&renamed, &excluded_docx), Content::Foreign);

    // Excluding `png` excludes a `.png` name, not a `.bin` whose bytes are PNG: the list
    // names file extensions, not content formats
    // (`src/formats/routing.rs::kind_of_content_name` bypasses the exclusion list for
    // signature names).
    let bin = dir.join("picture.bin");
    std::fs::write(&bin, png_bytes).expect("write png");
    let excluded_png = AppConfig {
        excluded_extensions: vec!["png".into()],
        ..AppConfig::default()
    };
    assert_eq!(of(&bin, &excluded_png), Content::Kind(PreviewType::Images));
    let named = dir.join("picture.png");
    std::fs::write(&named, png_bytes).expect("write png");
    assert_eq!(of(&named, &excluded_png), Content::Foreign);

    let _ = std::fs::remove_dir_all(&dir);
}
