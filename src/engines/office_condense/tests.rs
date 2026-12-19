use super::*;
use std::path::Path;

#[test]
fn family_comes_from_the_office_family_table() {
    assert_eq!(family_of(Path::new("report.DOCX")), Some(Family::Word));
    assert_eq!(family_of(Path::new("legacy.doc")), Some(Family::Word));
    assert_eq!(family_of(Path::new("book.xlsx")), Some(Family::Excel));
    assert_eq!(family_of(Path::new("talk.pptx")), Some(Family::PowerPoint));
    assert_eq!(family_of(Path::new("notes.txt")), None);
}

#[test]
fn missing_or_non_office_sources_fall_back_to_the_original() {
    let folder = std::env::temp_dir().join(format!(
        "rust-hover-preview-office-condense-fallback-{}",
        std::process::id()
    ));
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a test folder");
    let missing = folder.join("missing.docx");
    assert_eq!(prepare_for_hover(&missing, Family::Word, &folder), None);

    let text = folder.join("not-a-document.docx");
    std::fs::write(&text, b"plain text").expect("a file");
    assert_eq!(prepare_for_hover(&text, Family::Word, &folder), None);
    let _ = std::fs::remove_dir_all(&folder);
}

fn minimal_docx(path: &Path) {
    use std::io::Write;
    let members: [(&str, &[u8]); 4] = [
        (
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#,
        ),
        (
            "_rels/.rels",
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#,
        ),
        (
            "word/document.xml",
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#,
        ),
        (
            "word/_rels/document.xml.rels",
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#,
        ),
    ];
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    let mut writer = zip::ZipWriter::new(std::fs::File::create(path).expect("a zip"));
    for (name, bytes) in members {
        writer.start_file(name, options).expect("a member");
        writer.write_all(bytes).expect("bytes");
    }
    writer.finish().expect("finished zip");
}

#[test]
fn a_whole_document_request_never_gets_a_condensed_copy() {
    let folder = std::env::temp_dir().join(format!(
        "rust-hover-preview-office-condense-whole-{}",
        std::process::id()
    ));
    let _ = std::fs::remove_dir_all(&folder);
    let stage = folder.join("stage");
    std::fs::create_dir_all(&stage).expect("a test stage");
    let source = folder.join("report.docx");
    minimal_docx(&source);

    assert_eq!(
        prepare_for_request(&source, Family::Word, &stage, true),
        None,
        "a whole document request keeps the original"
    );
    let condensed = prepare_for_request(&source, Family::Word, &stage, false)
        .expect("a hover request gets a condensed copy");
    assert_eq!(
        condensed.extension().and_then(|ext| ext.to_str()),
        Some("docx")
    );
    assert!(condensed.is_file());
    let _ = std::fs::remove_dir_all(&folder);
}

/// Measure condensing one real file: `RHP_CONDENSE_PROBE=<path>` then
/// `cargo test -- --ignored --nocapture condense_probe`. `RHP_CONDENSE_OUT=<path>` copies
/// the synthetic document there for an engine to be pointed at.
#[test]
#[ignore = "reads the file named in RHP_CONDENSE_PROBE"]
fn condense_probe() {
    let Ok(source) = std::env::var("RHP_CONDENSE_PROBE") else {
        println!("set RHP_CONDENSE_PROBE to a document path");
        return;
    };
    let source = Path::new(&source);
    let Some(family) = family_of(source) else {
        println!("unclaimed extension: {}", source.display());
        return;
    };
    let stage = std::env::temp_dir().join(format!(
        "rust-hover-preview-condense-probe-{}",
        std::process::id()
    ));
    let _ = std::fs::remove_dir_all(&stage);
    std::fs::create_dir_all(&stage).expect("a probe stage");

    let started = std::time::Instant::now();
    let condensed = prepare_for_hover(source, family, &stage);
    let elapsed = started.elapsed();
    let source_len = std::fs::metadata(source)
        .map(|meta| meta.len())
        .unwrap_or(0);
    match condensed {
        Some(path) => {
            let len = std::fs::metadata(&path).map(|meta| meta.len()).unwrap_or(0);
            println!(
                "{family:?}: source {source_len} bytes -> condensed {len} bytes in {elapsed:?} ({})",
                path.display()
            );
            if let Ok(out) = std::env::var("RHP_CONDENSE_OUT") {
                std::fs::copy(&path, Path::new(&out)).expect("copied condensed probe output");
            }
        }
        None => println!("{family:?}: no condensed copy from {source_len} bytes after {elapsed:?}"),
    }
    let _ = std::fs::remove_dir_all(&stage);
}
