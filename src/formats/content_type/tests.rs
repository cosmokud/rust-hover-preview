use super::*;

/// A file of one name holding the front of a format, answered the way a hover asks it:
/// the bytes through the two signature tables, and the name through the third.
fn classified(name: &str, content: &[u8]) -> Content {
    if let Some(names) = detected_names(content) {
        return classify(Path::new(name), names, &AppConfig::default());
    }

    crate::formats::text_formats::lookup_extension(Path::new(name))
        .and_then(|extension| kind_by_name(&extension, content))
        .unwrap_or(Content::Unknown)
}

/// The database header a Palm OS document opens with: the name it is filed under, the
/// four-character type and creator of the application that wrote it, and the count of
/// the records that follow.
fn palm_database(name: &str, kind: &[u8; 4], creator: &[u8; 4]) -> Vec<u8> {
    let mut header = vec![0u8; 78 + 8];
    header[..name.len()].copy_from_slice(name.as_bytes());
    header[60..64].copy_from_slice(kind);
    header[64..68].copy_from_slice(creator);
    header[76..78].copy_from_slice(&1u16.to_be_bytes());
    header
}

/// The same header with the two identifiers a Mobipocket book is defined by — the type `BOOK`
/// and the creator `MOBI` — and the record a MOBI header of its own begins in.
fn mobipocket() -> Vec<u8> {
    let mut header = palm_database("A Book", b"BOOK", b"MOBI");
    header.extend_from_slice(b"MOBI");
    header
}

/// The front of a file whose magic sits an offset into it rather than at its front — a disk
/// image's, or the volume signature of a Macintosh one — as the bytes a probe would hold.
fn at_offset(offset: usize, magic: &[u8]) -> Vec<u8> {
    let mut probe = vec![0u8; offset + magic.len()];
    probe[offset..].copy_from_slice(magic);
    probe
}

/// A probe of `needle` at an offset, for the formats whose marker is not at the front
/// of the file.
fn padded(offset: usize, needle: &[u8]) -> Vec<u8> {
    let mut probe = vec![0u8; offset + needle.len()];
    probe[offset..].copy_from_slice(needle);

    probe
}

/// The head of a package that declares its own type: the first entry of the archive is
/// a stored `mimetype` entry, and the type itself follows the thirty-byte header of
/// that entry and the eight characters of its name.
fn declared_package(mime: &str) -> Vec<u8> {
    let mut probe = vec![0u8; 38];

    probe[..4].copy_from_slice(b"PK\x03\x04");
    probe[26..28].copy_from_slice(&8u16.to_le_bytes());
    probe[30..38].copy_from_slice(b"mimetype");
    probe.extend_from_slice(mime.as_bytes());
    // The next record of the archive, which is what a reader of the declaration finds
    // where the type ends.
    probe.extend_from_slice(b"PK\x03\x04");

    probe
}

mod answers;
mod table;

/// `of_reaching_config` snapshots `CONFIG` under a short lock before performing disk I/O.
/// Verify it classifies a real file on disk cleanly and leaves `CONFIG` unlocked afterwards.
#[test]
fn of_reaching_config_snapshots_config_and_classifies_without_holding_lock() {
    let dir = std::env::temp_dir().join("rhp-probe-config-snapshot-test");
    let _ = std::fs::create_dir_all(&dir);
    let path = dir.join("fake_doc.docx");
    // PNG signature inside a `.docx` name -> content_type overrides to Images.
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

/// The global exclusion list answers before the file is opened: a name it carries is never
/// previewed, whatever the file's own bytes say it is, and a name it does not carry still has
/// its bytes override the extension as before.
#[test]
fn an_excluded_name_is_foreign_whatever_its_bytes_say() {
    let dir = std::env::temp_dir().join("rhp-probe-exclusion-test");
    let _ = std::fs::create_dir_all(&dir);
    let png_bytes = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR";

    // A PNG under a document's name: the bytes outrank the name, so it is a picture normally.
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

    // And excluding `png` excludes a `.png` name, not a `.bin` whose bytes happen to be a PNG:
    // the list names extensions of files, not formats a file's content answers with.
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
