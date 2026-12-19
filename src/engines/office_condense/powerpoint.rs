//! PowerPoint OOXML packages: keep the first slide and the layout, master, theme and media
//! it reaches, and drop every other slide.
//!
//! The cut is exact because a presentation lists its slides in `ppt/presentation.xml`: the
//! first `<p:sldId>` of `<p:sldIdLst>` is the slide a hover shows, so the rest of the list
//! and the parts reachable only from the dropped slides go with it.

use super::opc::{
    close_tag_start, finish_package, internal_target, open_tag_end, referenced_ids_of_xml,
    relationships_for, rels_path_for, write_relationships, Package, XML_PART_CAP,
};
use roxmltree::Document;
use std::collections::{HashMap, HashSet, VecDeque};
use std::path::Path;

/// Keep the first slide of a `.pptx` package in a condensed package at `target`.
pub(crate) fn prune_pptx(source: &Path, target: &Path) -> bool {
    prune_pptx_inner(source, target).is_some()
}

fn prune_pptx_inner(source: &Path, target: &Path) -> Option<()> {
    let mut package = Package::open(source)?;
    let presentation_xml = package.read_string("ppt/presentation.xml", XML_PART_CAP)?;
    let condensed_xml = condense_presentation_xml(&presentation_xml)?;
    let referenced_ids = referenced_ids_of_xml(&condensed_xml)?;

    let mut kept: HashSet<String> = HashSet::new();
    let mut modified: HashMap<String, Vec<u8>> = HashMap::new();
    let mut queue: VecDeque<String> = VecDeque::new();

    kept.insert("ppt/presentation.xml".to_owned());
    modified.insert(
        "ppt/presentation.xml".to_owned(),
        condensed_xml.into_bytes(),
    );

    for name in [
        "ppt/presProps.xml",
        "ppt/viewProps.xml",
        "ppt/tableStyles.xml",
    ] {
        if package.has(name) {
            include_part(name, &mut kept, &mut queue);
        }
    }

    let main_rels_name = rels_path_for("ppt/presentation.xml")?;
    let had_main_rels = package.has(&main_rels_name);
    let main_rels = relationships_for(&mut package, "ppt/presentation.xml")?;
    let mut kept_main_rels = Vec::new();
    for relationship in main_rels {
        if relationship.external {
            if referenced_ids.contains(&relationship.id) {
                kept_main_rels.push(relationship);
            }
            continue;
        }
        let Some(part) = internal_target("ppt/presentation.xml", &relationship) else {
            continue;
        };
        if !package.has(&part) {
            continue;
        }
        if referenced_ids.contains(&relationship.id)
            || is_presentation_auxiliary(&relationship.kind, &part)
            || kept.contains(&part)
        {
            include_part(&part, &mut kept, &mut queue);
            kept_main_rels.push(relationship);
        }
    }
    if !kept_main_rels
        .iter()
        .any(|relationship| relationship.kind.rsplit('/').next() == Some("slide"))
    {
        return None;
    }
    if had_main_rels || !kept_main_rels.is_empty() {
        modified.insert(
            main_rels_name.clone(),
            write_relationships(&kept_main_rels).into_bytes(),
        );
        kept.insert(main_rels_name);
    }

    // Follow relationships from kept parts. A slide keeps its layout and the media or
    // charts it actually references; notes and comments are dropped. A layout keeps its
    // master and what it references. A master keeps its whole relationship list so every
    // layout it owns stays reachable.
    while let Some(part) = queue.pop_front() {
        if !package.has(&part) {
            continue;
        }
        let Some(rels_name) = rels_path_for(&part) else {
            continue;
        };
        if !package.has(&rels_name) {
            continue;
        }
        let rels = relationships_for(&mut package, &part)?;
        let mut kept_rels = Vec::new();

        if is_slide_part(&part) || is_layout_part(&part) {
            let xml = package.read_string(&part, XML_PART_CAP)?;
            let ids = referenced_ids_of_xml(&xml)?;
            let structural = if is_slide_part(&part) {
                "slideLayout"
            } else {
                "slideMaster"
            };
            for relationship in rels {
                if relationship.external {
                    if ids.contains(&relationship.id) {
                        kept_rels.push(relationship);
                    }
                    continue;
                }
                let Some(target_part) = internal_target(&part, &relationship) else {
                    continue;
                };
                if !package.has(&target_part) {
                    continue;
                }
                let kind = relationship.kind.rsplit('/').next().unwrap_or("");
                if ids.contains(&relationship.id) || kind == structural || kind == "themeOverride" {
                    include_part(&target_part, &mut kept, &mut queue);
                    kept_rels.push(relationship);
                }
            }
        } else {
            for relationship in rels {
                if relationship.external {
                    kept_rels.push(relationship);
                    continue;
                }
                let Some(target_part) = internal_target(&part, &relationship) else {
                    continue;
                };
                if package.has(&target_part) {
                    include_part(&target_part, &mut kept, &mut queue);
                    kept_rels.push(relationship);
                }
            }
        }

        modified.insert(
            rels_name.clone(),
            write_relationships(&kept_rels).into_bytes(),
        );
        kept.insert(rels_name);
    }

    finish_package(&mut package, &mut kept, &mut modified, target)
}

/// Add a part to the kept set and queue it for its relationship closure.
fn include_part(part: &str, kept: &mut HashSet<String>, queue: &mut VecDeque<String>) {
    if kept.insert(part.to_owned()) {
        queue.push_back(part.to_owned());
    }
}

/// Whether a presentation relationship names a master, theme or presentation-level property
/// part that a first-slide copy keeps even when the slide XML does not reference its id.
fn is_presentation_auxiliary(kind: &str, target: &str) -> bool {
    let kind = kind.rsplit('/').next().unwrap_or(kind);
    matches!(
        kind,
        "slideMaster"
            | "notesMaster"
            | "handoutMaster"
            | "theme"
            | "themeOverride"
            | "presProps"
            | "viewProps"
            | "tableStyles"
    ) || target.starts_with("ppt/theme/")
}

fn is_slide_part(part: &str) -> bool {
    part.starts_with("ppt/slides/") && part.ends_with(".xml")
}

fn is_layout_part(part: &str) -> bool {
    part.starts_with("ppt/slideLayouts/") && part.ends_with(".xml")
}

/// Rewrite `ppt/presentation.xml` to list only its first slide.
fn condense_presentation_xml(xml: &str) -> Option<String> {
    let document = Document::parse(xml).ok()?;
    let slide_list = document
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == "sldIdLst")?;
    let first_slide = slide_list
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == "sldId")?;
    let open_end = open_tag_end(xml, slide_list)?;
    let close_start = close_tag_start(xml, slide_list)?;
    let range = first_slide.range();
    if range.start < open_end || range.end > close_start {
        return None;
    }

    let mut out = String::with_capacity(xml.len().min(1024 * 1024));
    out.push_str(&xml[..open_end]);
    out.push('\n');
    out.push_str(&xml[range]);
    out.push('\n');
    out.push_str(&xml[close_start..]);
    Some(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use roxmltree::Document as Xml;
    use std::io::Write;
    use std::path::PathBuf;

    fn test_folder(name: &str) -> PathBuf {
        let folder = std::env::temp_dir().join(format!(
            "rust-hover-preview-office-condense-{name}-{}",
            std::process::id()
        ));
        let _ = std::fs::remove_dir_all(&folder);
        std::fs::create_dir_all(&folder).expect("a test folder");
        folder
    }

    fn write_zip(path: &Path, members: &[(&str, Vec<u8>)]) {
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        let mut writer = zip::ZipWriter::new(std::fs::File::create(path).expect("a zip to write"));
        for (name, bytes) in members {
            writer.start_file(*name, options).expect("a member");
            writer.write_all(bytes).expect("member bytes");
        }
        writer.finish().expect("a finished zip");
    }

    fn read_zip(path: &Path) -> HashMap<String, Vec<u8>> {
        let mut archive =
            zip::ZipArchive::new(std::fs::File::open(path).expect("a zip to read")).expect("a zip");
        let mut map = HashMap::new();
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index).expect("an entry");
            let mut bytes = Vec::new();
            std::io::Read::read_to_end(&mut entry, &mut bytes).expect("entry bytes");
            map.insert(entry.name().to_string(), bytes);
        }
        map
    }

    fn fixture_members() -> Vec<(&'static str, Vec<u8>)> {
        vec![
            (
                "[Content_Types].xml",
                br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
<Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
<Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
</Types>"#
                    .to_vec(),
            ),
            (
                "_rels/.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"#
                    .to_vec(),
            ),
            (
                "ppt/presentation.xml",
                br#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
<p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/><p:sldId id="258" r:id="rId4"/></p:sldIdLst>
<p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>"#
                    .to_vec(),
            ),
            (
                "ppt/_rels/presentation.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
</Relationships>"#
                    .to_vec(),
            ),
            (
                "ppt/presProps.xml",
                br#"<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#
                    .to_vec(),
            ),
            (
                "ppt/slides/slide1.xml",
                br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:pic><p:blipFill><a:blip r:embed="rIdImage"/></p:blipFill></p:pic></p:spTree></p:cSld></p:sld>"#
                    .to_vec(),
            ),
            (
                "ppt/slides/_rels/slide1.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
<Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
<Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
</Relationships>"#
                    .to_vec(),
            ),
            (
                "ppt/slides/slide2.xml",
                b"<p:sld xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"><p:cSld/></p:sld>".to_vec(),
            ),
            (
                "ppt/slides/slide3.xml",
                b"<p:sld xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"><p:cSld/></p:sld>".to_vec(),
            ),
            (
                "ppt/slideLayouts/slideLayout1.xml",
                br#"<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#
                    .to_vec(),
            ),
            (
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"#
                    .to_vec(),
            ),
            (
                "ppt/slideMasters/slideMaster1.xml",
                br#"<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#
                    .to_vec(),
            ),
            (
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>"#
                    .to_vec(),
            ),
            (
                "ppt/theme/theme1.xml",
                br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"/>"#
                    .to_vec(),
            ),
            (
                "ppt/notesSlides/notesSlide1.xml",
                b"<p:notes xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"/>".to_vec(),
            ),
            ("ppt/media/image1.png", vec![0x89, b'P', b'N', b'G', 1]),
            ("ppt/media/slide2.png", vec![0x89, b'P', b'N', b'G', 2]),
        ]
    }

    #[test]
    fn keeps_only_the_first_slide_and_its_layout_and_media() {
        let folder = test_folder("ppt-first-slide");
        let source = folder.join("deck.pptx");
        let target = folder.join("condensed.pptx");
        write_zip(&source, &fixture_members());

        assert!(prune_pptx(&source, &target));
        let members = read_zip(&target);
        let presentation = String::from_utf8(members["ppt/presentation.xml"].clone()).expect("xml");
        assert_eq!(presentation.matches("<p:sldId ").count(), 1);
        assert!(presentation.contains("r:id=\"rId2\""));
        assert!(!presentation.contains("r:id=\"rId3\""));
        assert!(presentation.contains("sldMasterIdLst"));

        assert!(members.contains_key("ppt/slides/slide1.xml"));
        assert!(!members.contains_key("ppt/slides/slide2.xml"));
        assert!(!members.contains_key("ppt/slides/slide3.xml"));
        assert!(members.contains_key("ppt/slideLayouts/slideLayout1.xml"));
        assert!(members.contains_key("ppt/slideMasters/slideMaster1.xml"));
        assert!(members.contains_key("ppt/theme/theme1.xml"));
        assert!(members.contains_key("ppt/presProps.xml"));
        assert!(members.contains_key("ppt/media/image1.png"));
        assert!(!members.contains_key("ppt/media/slide2.png"));
        assert!(
            !members.contains_key("ppt/notesSlides/notesSlide1.xml"),
            "notes of the kept slide are not needed for the page"
        );

        let slide_rels =
            String::from_utf8(members["ppt/slides/_rels/slide1.xml.rels"].clone()).unwrap();
        assert!(slide_rels.contains("slideLayout1.xml"));
        assert!(slide_rels.contains("image1.png"));
        assert!(!slide_rels.contains("notesSlide1.xml"));

        let types = String::from_utf8(members["[Content_Types].xml"].clone()).unwrap();
        assert!(types.contains("/ppt/slides/slide1.xml"));
        assert!(!types.contains("/ppt/slides/slide2.xml"));
        assert!(!types.contains("/ppt/notesSlides/notesSlide1.xml"));

        let parsed = Xml::parse(&presentation).expect("valid presentation XML");
        assert_eq!(parsed.root_element().tag_name().name(), "presentation");
        let _ = std::fs::remove_dir_all(&folder);
    }

    #[test]
    fn malformed_or_slideless_packages_fall_back_to_the_original() {
        let folder = test_folder("ppt-malformed");
        let broken = folder.join("broken.pptx");
        std::fs::write(&broken, b"not a zip").expect("a file");
        assert!(!prune_pptx(&broken, &folder.join("out.pptx")));

        let slideless = folder.join("empty.pptx");
        let mut members = fixture_members();
        members.retain(|(name, _)| *name != "ppt/presentation.xml");
        members.push((
            "ppt/presentation.xml",
            br#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldIdLst/></p:presentation>"#.to_vec(),
        ));
        write_zip(&slideless, &members);
        assert!(!prune_pptx(&slideless, &folder.join("out2.pptx")));
        let _ = std::fs::remove_dir_all(&folder);
    }
}
