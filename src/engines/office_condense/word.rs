//! Word OOXML packages: keep the first few pages of `word/document.xml`, the styles and
//! the media those pages reach, and drop everything after them.
//!
//! The cut is made between top-level body elements — whole paragraphs, tables and other
//! blocks — so a paragraph or table is never left half written. Word records where its
//! pages broke in `w:lastRenderedPageBreak`; explicit page breaks, `w:pageBreakBefore` and
//! paragraph-level section breaks count the same way. A document written by something that
//! records none of those is cut on a generous text budget instead, which over-extracts
//! rather than ever cutting page 1.

use super::opc::{
    content_types_with_only, escape_xml, internal_target, referenced_relationship_ids,
    relationships_for, rels_path_for, write_package, write_relationships, OutputPart, Package,
    Relationship, XML_PART_CAP,
};
use roxmltree::{Document, Node};
use std::collections::{HashMap, HashSet, VecDeque};
use std::path::Path;

/// How many page boundaries to pass before the cut is made: the hover shows page 1, and
/// keeping pages 2 and 3 as well leaves room for layout differences and automatic breaks.
pub(crate) const PAGE_BOUNDARIES_TO_KEEP: usize = 3;
/// A fallback text budget for documents with no page-break markers at all: several ordinary
/// pages' worth of characters, far past page 1.
const FALLBACK_CHAR_BUDGET: usize = 60_000;
/// A fallback top-level block budget for documents of many tiny or empty paragraphs.
const FALLBACK_ELEMENT_BUDGET: usize = 5_000;

/// Parts that a Word document keeps for its styles and layout, by part name. They are small
/// and are needed for the kept pages to look like the original; their relationship parts
/// (themes and fonts may carry media) are followed by the same closure as every other part.
const WORD_AUX_PART_NAMES: &[&str] = &[
    "word/styles.xml",
    "word/stylesWithEffects.xml",
    "word/settings.xml",
    "word/webSettings.xml",
    "word/fontTable.xml",
    "word/numbering.xml",
    "word/footnotes.xml",
    "word/endnotes.xml",
    "word/comments.xml",
];

/// Keep the first pages of a `.docx` package in a condensed package at `target`.
pub(crate) fn prune_docx(source: &Path, target: &Path) -> bool {
    prune_docx_inner(source, target).is_some()
}

fn prune_docx_inner(source: &Path, target: &Path) -> Option<()> {
    let mut package = Package::open(source)?;
    let document_xml = package.read_string("word/document.xml", XML_PART_CAP)?;
    let condensed_xml = condense_document_xml(&document_xml)?;

    // Rebuild the package around the kept document.
    let mut kept: HashSet<String> = HashSet::new();
    let mut modified: HashMap<String, Vec<u8>> = HashMap::new();
    let mut queue: VecDeque<String> = VecDeque::new();

    kept.insert("word/document.xml".to_owned());
    modified.insert(
        "word/document.xml".to_owned(),
        condensed_xml.as_bytes().to_vec(),
    );

    let referenced_ids = referenced_ids_of_xml(&condensed_xml)?;

    // Auxiliary parts this document has are kept whole, whether or not the main
    // relationship part names them; a package that is missing its relationship for one
    // still has the part and Word can find it when the relationship is present. Parts
    // that are absent are skipped.
    for name in WORD_AUX_PART_NAMES {
        if package.has(name) {
            include_part(name, &mut kept, &mut queue);
        }
    }
    for theme in ["word/theme/theme1.xml", "word/theme/theme2.xml"] {
        if package.has(theme) {
            include_part(theme, &mut kept, &mut queue);
        }
    }

    // Main document relationships: auxiliary parts and anything the kept document XML
    // references survive; everything else (other pages' images, headers, charts, OLE
    // objects, VBA, custom XML) is dropped.
    let main_rels_name = rels_path_for("word/document.xml")?;
    let had_main_rels = package.has(&main_rels_name);
    let main_rels = relationships_for(&mut package, "word/document.xml")?;
    let mut kept_main_rels = Vec::new();
    for relationship in main_rels {
        if relationship.external {
            if referenced_ids.contains(&relationship.id) {
                kept_main_rels.push(relationship);
            }
            continue;
        }
        let Some(part) = internal_target("word/document.xml", &relationship) else {
            continue;
        };
        if !package.has(&part) {
            continue;
        }
        let auxiliary = is_word_auxiliary(&relationship.kind, &part);
        if referenced_ids.contains(&relationship.id) || auxiliary || kept.contains(&part) {
            include_part(&part, &mut kept, &mut queue);
            kept_main_rels.push(relationship);
        }
    }
    if had_main_rels || !kept_main_rels.is_empty() {
        modified.insert(
            main_rels_name.clone(),
            write_relationships(&kept_main_rels).into_bytes(),
        );
        kept.insert(main_rels_name);
    }

    // Follow the relationship parts of every kept part, keeping each internal target that
    // exists in the original package. This is what carries a header's logo, a chart's
    // embedded workbook and a theme's images along with the part that names them.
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
        modified.insert(
            rels_name.clone(),
            write_relationships(&kept_rels).into_bytes(),
        );
        kept.insert(rels_name);
    }

    // The package root: its root relationships name the main part and document properties.
    // Document properties are small and harmless to carry; anything else is kept only when
    // it is already in the package we are building.
    let root_rels_name = "_rels/.rels";
    if !package.has(root_rels_name) {
        return None;
    }
    let root_rels = relationships_for(&mut package, "")?;
    let mut kept_root_rels = Vec::new();
    for relationship in root_rels {
        if relationship.external {
            kept_root_rels.push(relationship);
            continue;
        }
        let Some(target_part) = internal_target("", &relationship) else {
            continue;
        };
        if kept.contains(&target_part) {
            kept_root_rels.push(relationship);
        } else if target_part.starts_with("docProps/")
            && package.has(&target_part)
            && package
                .size(&target_part)
                .is_some_and(|size| size <= 1024 * 1024)
        {
            kept.insert(target_part);
            kept_root_rels.push(relationship);
        }
    }
    modified.insert(
        root_rels_name.to_owned(),
        write_relationships(&kept_root_rels).into_bytes(),
    );
    kept.insert(root_rels_name.to_owned());

    // Content types name the parts that remain; dangling overrides for dropped parts are
    // removed.
    let content_types_name = "[Content_Types].xml";
    if !package.has(content_types_name) {
        return None;
    }
    let content_types = package.read_string(content_types_name, XML_PART_CAP)?;
    let rewritten_types = content_types_with_only(&content_types, &kept)?;
    modified.insert(content_types_name.to_owned(), rewritten_types.into_bytes());

    let mut parts = Vec::with_capacity(kept.len() + 1);
    let mut written: HashSet<String> = HashSet::new();
    parts.push(OutputPart::bytes(
        content_types_name,
        modified
            .remove(content_types_name)
            .expect("content types were just rewritten"),
    ));
    written.insert(content_types_name.to_owned());
    let mut names: Vec<String> = kept
        .iter()
        .filter(|name| !written.contains(*name))
        .cloned()
        .collect();
    names.sort();
    for name in names {
        if !written.insert(name.clone()) {
            continue;
        }
        if let Some(bytes) = modified.remove(&name) {
            parts.push(OutputPart::bytes(name, bytes));
        } else if package.has(&name) {
            parts.push(OutputPart::copy(name));
        }
    }

    write_package(&mut package, target, parts)
}

/// Add a part to the kept set and queue it for its relationship closure. A part already
/// kept is not queued twice, which is what keeps a cyclic relationship walk finite.
fn include_part(part: &str, kept: &mut HashSet<String>, queue: &mut VecDeque<String>) {
    if kept.insert(part.to_owned()) {
        queue.push_back(part.to_owned());
    }
}

/// Whether a main-document relationship names a part that belongs to styles and layout
/// rather than to page content.
fn is_word_auxiliary(kind: &str, target: &str) -> bool {
    let kind = kind.rsplit('/').next().unwrap_or(kind);
    matches!(
        kind,
        "styles"
            | "stylesWithEffects"
            | "theme"
            | "themeOverride"
            | "fontTable"
            | "numbering"
            | "settings"
            | "webSettings"
            | "footnotes"
            | "endnotes"
            | "comments"
            | "people"
    ) || target.starts_with("word/theme/")
}

/// Rewrite `word/document.xml` to its first few pages.
fn condense_document_xml(xml: &str) -> Option<String> {
    let document = Document::parse(xml).ok()?;
    let body = document
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == "body")?;
    let body_open_end = open_tag_end(xml, body)?;
    let body_close_start = close_tag_start(xml, body)?;

    // The final body-level `w:sectPr` carries page size, margins, headers and footers for
    // the section; it is always kept even when the body children before it are cut.
    let mut final_sect_pr: Option<(usize, usize)> = None;
    for child in body.children().filter(Node::is_element) {
        if child.tag_name().name() == "sectPr" {
            let range = child.range();
            final_sect_pr = Some((range.start, range.end));
        }
    }

    let mut cut_end = body_open_end;
    let mut boundaries = 0usize;
    let mut characters = 0usize;
    let mut elements = 0usize;

    for child in body.children() {
        if let Some((start, _)) = final_sect_pr {
            if child.range().start == start && child.is_element() {
                break;
            }
        }
        let range = child.range();
        cut_end = range.end;

        if child.is_element() {
            elements += 1;
            characters += child
                .descendants()
                .filter_map(|node| node.text())
                .map(|text| text.chars().count())
                .sum::<usize>();
            boundaries += count_page_boundaries(&xml[range.clone()]);
        } else if let Some(text) = child.text() {
            characters += text.chars().count();
        }

        if boundaries >= PAGE_BOUNDARIES_TO_KEEP
            || characters >= FALLBACK_CHAR_BUDGET
            || elements >= FALLBACK_ELEMENT_BUDGET
        {
            break;
        }
    }

    let mut out = String::with_capacity(xml.len().min(2 * 1024 * 1024));
    out.push_str(&xml[..cut_end]);
    if let Some((start, end)) = final_sect_pr {
        if start >= cut_end {
            out.push('\n');
            out.push_str(&xml[start..end]);
        }
    }
    out.push('\n');
    out.push_str(&xml[body_close_start..]);
    Some(out)
}

/// Where the opening tag of `element` ends (just past its `>`), respecting quoted
/// attributes so a `>` inside an attribute value is not taken for the tag end.
fn open_tag_end(xml: &str, element: Node) -> Option<usize> {
    let start = element.range().start;
    let bytes = xml.as_bytes();
    let mut index = start;
    let mut quote = None;
    while index < bytes.len() {
        let byte = bytes[index];
        match quote {
            Some(open) => {
                if byte == open {
                    quote = None;
                }
            }
            None => match byte {
                b'"' | b'\'' => quote = Some(byte),
                b'>' => return Some(index + 1),
                _ => {}
            },
        }
        index += 1;
    }
    None
}

/// Where the closing tag of `element` starts, or `None` for a self-closing element. The
/// tag name is read verbatim (prefix included) so a prefixed document is spliced faithfully.
fn close_tag_start(xml: &str, element: Node) -> Option<usize> {
    let start = element.range().start;
    let open_end = open_tag_end(xml, element)?;
    let open_tag = &xml[start..open_end];
    if open_tag.trim_end().ends_with("/>") {
        return None;
    }
    let name_end = open_tag[1..]
        .find(|character: char| character.is_whitespace() || character == '/' || character == '>')
        .map(|offset| start + 1 + offset)?;
    let name = &xml[start + 1..name_end];
    let close_marker = format!("</{name}");
    xml[start..element.range().end]
        .rfind(&close_marker)
        .map(|offset| start + offset)
}

/// Count the page boundaries a top-level body element contains. Every boundary is counted
/// conservatively: an element may contribute more than one, which only ever over-extracts.
fn count_page_boundaries(xml: &str) -> usize {
    let bytes = xml.as_bytes();
    let mut count = 0usize;
    let mut index = 0usize;
    while index < bytes.len() {
        if bytes[index] != b'<' {
            index += 1;
            continue;
        }
        // Comments, CDATA and processing instructions are not elements.
        if xml[index..].starts_with("<!--") {
            index = xml[index + 4..]
                .find("-->")
                .map(|offset| index + 4 + offset + 3)
                .unwrap_or(bytes.len());
            continue;
        }
        if xml[index..].starts_with("<![CDATA[") {
            index = xml[index + 9..]
                .find("]]>")
                .map(|offset| index + 9 + offset + 3)
                .unwrap_or(bytes.len());
            continue;
        }
        if xml[index..].starts_with("<?") {
            index = xml[index + 2..]
                .find("?>")
                .map(|offset| index + 2 + offset + 2)
                .unwrap_or(bytes.len());
            continue;
        }
        if xml[index..].starts_with("<!") {
            index = xml[index..]
                .find('>')
                .map(|offset| index + offset + 1)
                .unwrap_or(bytes.len());
            continue;
        }

        let closing = bytes.get(index + 1) == Some(&b'/');
        let name_start = index + if closing { 2 } else { 1 };
        let mut name_end = name_start;
        while name_end < bytes.len()
            && !matches!(bytes[name_end], b' ' | b'\t' | b'\r' | b'\n' | b'>' | b'/')
        {
            name_end += 1;
        }
        let tag_name = &xml[name_start..name_end];
        let local = tag_name.rsplit(':').next().unwrap_or(tag_name);

        if !closing {
            let tag_end = tag_end_from(xml, index).unwrap_or(bytes.len());
            let tag = &xml[index..tag_end];
            match local {
                "lastRenderedPageBreak" => count += 1,
                "br" if attribute_is(tag, "type", "page") => count += 1,
                "pageBreakBefore" => {
                    let explicitly_off = ["false", "0", "off"]
                        .iter()
                        .any(|value| attribute_is(tag, "val", value));
                    if !explicitly_off {
                        count += 1;
                    }
                }
                "sectPr" => count += 1,
                _ => {}
            }
            index = tag_end;
        } else {
            index = tag_end_from(xml, index).unwrap_or(bytes.len());
        }
    }
    count
}

/// The position just past the `>` of the tag beginning at `start`, respecting quoted
/// attribute values.
fn tag_end_from(xml: &str, start: usize) -> Option<usize> {
    let bytes = xml.as_bytes();
    let mut index = start;
    let mut quote = None;
    while index < bytes.len() {
        let byte = bytes[index];
        match quote {
            Some(open) => {
                if byte == open {
                    quote = None;
                }
            }
            None => match byte {
                b'"' | b'\'' => quote = Some(byte),
                b'>' => return Some(index + 1),
                _ => {}
            },
        }
        index += 1;
    }
    None
}

/// Whether a raw tag has an attribute with local name `name` and value `value`.
fn attribute_is(tag: &str, name: &str, value: &str) -> bool {
    let bytes = tag.as_bytes();
    let needle = name.as_bytes();
    let mut index = 0usize;
    while index + needle.len() <= bytes.len() {
        let before_ok =
            index == 0 || matches!(bytes[index - 1], b' ' | b'\t' | b'\r' | b'\n' | b':');
        if before_ok && bytes[index..].starts_with(needle) {
            let mut cursor = index + needle.len();
            while cursor < bytes.len() && matches!(bytes[cursor], b' ' | b'\t' | b'\r' | b'\n') {
                cursor += 1;
            }
            if bytes.get(cursor) == Some(&b'=') {
                cursor += 1;
                while cursor < bytes.len() && matches!(bytes[cursor], b' ' | b'\t' | b'\r' | b'\n')
                {
                    cursor += 1;
                }
                let Some(&quote) = bytes.get(cursor) else {
                    return false;
                };
                if quote == b'"' || quote == b'\'' {
                    cursor += 1;
                    let start = cursor;
                    while cursor < bytes.len() && bytes[cursor] != quote {
                        cursor += 1;
                    }
                    if cursor <= bytes.len() && &tag[start..cursor] == value {
                        return true;
                    }
                }
            }
        }
        index += 1;
    }
    false
}

fn referenced_ids_of_xml(xml: &str) -> Option<HashSet<String>> {
    let document = Document::parse(xml).ok()?;
    Some(referenced_relationship_ids(document.root_element()))
}

/// A synthetic minimal Word package is useful outside this module too (the legacy `.doc`
/// reader writes one), so the shared part-building pieces live here as well.
#[allow(dead_code)]
pub(crate) mod minimal {
    use super::*;

    /// The content types of a minimal Word package, with an override for each optional part
    /// named and a default for the image extensions present.
    pub(crate) fn content_types(image_extensions: &[&str]) -> String {
        let mut out = String::from(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
             <Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
             <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
             <Default Extension=\"xml\" ContentType=\"application/xml\"/>",
        );
        let mut extensions: Vec<&str> = image_extensions.to_vec();
        extensions.sort_unstable();
        extensions.dedup();
        for extension in extensions {
            let content_type = match extension {
                "png" => "image/png",
                "jpg" | "jpeg" => "image/jpeg",
                "gif" => "image/gif",
                "bmp" => "image/bmp",
                "tif" | "tiff" => "image/tiff",
                "emf" => "image/x-emf",
                "wmf" => "image/x-wmf",
                _ => continue,
            };
            out.push_str("<Default Extension=\"");
            out.push_str(&escape_xml(extension));
            out.push_str("\" ContentType=\"");
            out.push_str(content_type);
            out.push_str("\"/>");
        }
        out.push_str(
            "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>\
             <Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>\
             </Types>",
        );
        out
    }

    /// The package root relationships of a minimal Word package.
    pub(crate) fn root_relationships() -> String {
        write_relationships(&[Relationship {
            id: "rId1".into(),
            kind:
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
                    .into(),
            target: "word/document.xml".into(),
            external: false,
        }])
    }

    /// The document relationships of a minimal Word package: style plus one relationship per
    /// embedded image, in the order the images were numbered.
    pub(crate) fn document_relationships(image_ids: &[(String, String)]) -> String {
        let mut relationships = vec![Relationship {
            id: "rIdStyles".into(),
            kind: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
                .into(),
            target: "styles.xml".into(),
            external: false,
        }];
        for (id, target) in image_ids {
            relationships.push(Relationship {
                id: id.clone(),
                kind: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
                    .into(),
                target: target.clone(),
                external: false,
            });
        }
        write_relationships(&relationships)
    }

    /// A minimal `word/styles.xml` whose document defaults are the given font name and
    /// half-point size, plus a Normal paragraph style.
    pub(crate) fn styles_document(default_font: &str, default_size_half_points: u32) -> String {
        let font = escape_xml(default_font);
        format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
             <w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">\
             <w:docDefaults><w:rPrDefault><w:rPr>\
             <w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\" w:eastAsia=\"{font}\" w:cs=\"{font}\"/>\
             <w:sz w:val=\"{default_size_half_points}\"/>\
             <w:szCs w:val=\"{default_size_half_points}\"/>\
             </w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>\
             <w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">\
             <w:name w:val=\"Normal\"/><w:qFormat/></w:style>\
             </w:styles>"
        )
    }
}

#[cfg(test)]
mod tests {
    use super::*;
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

    fn minimal_package(document_body: &str) -> Vec<(&'static str, Vec<u8>)> {
        let document = format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
             <w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" \
             xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\
             <w:body>{document_body}</w:body></w:document>"
        );
        vec![
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
<Override PartName="/word/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>
</Types>"#
                    .as_bytes()
                    .to_vec(),
            ),
            (
                "_rels/.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#
                    .as_bytes()
                    .to_vec(),
            ),
            ("word/document.xml", document.into_bytes()),
            (
                "word/_rels/document.xml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
<Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
<Relationship Id="rIdUnused" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/unused.png"/>
<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
</Relationships>"#
                    .as_bytes()
                    .to_vec(),
            ),
            (
                "word/styles.xml",
                r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#
                    .as_bytes()
                    .to_vec(),
            ),
            (
                "word/header1.xml",
                r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="rIdLogo"/></w:drawing></w:r></w:p></w:hdr>"#
                    .as_bytes()
                    .to_vec(),
            ),
            (
                "word/_rels/header1.xml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
</Relationships>"#
                    .as_bytes()
                    .to_vec(),
            ),
            ("word/media/image1.png", vec![0x89, b'P', b'N', b'G', 1]),
            ("word/media/logo.png", vec![0x89, b'P', b'N', b'G', 2]),
            ("word/media/unused.png", b"unused".to_vec()),
            ("word/media/after.png", b"after".to_vec()),
            ("word/vbaProject.bin", b"macro".to_vec()),
        ]
    }

    fn bound_document(paragraphs: &[&str], final_sect: &str) -> String {
        let mut body = String::new();
        for paragraph in paragraphs {
            body.push_str(paragraph);
        }
        body.push_str(final_sect);
        body
    }

    #[test]
    fn keeps_the_first_three_pages_and_drops_the_rest_and_unused_media() {
        let folder = test_folder("word-docx-pages");
        let source = folder.join("long.docx");
        let target = folder.join("condensed.docx");
        let p = |n: usize| {
            format!("<w:p><w:r><w:t>Page{n}</w:t></w:r><w:r><w:lastRenderedPageBreak/></w:r></w:p>")
        };
        // Page 4 has a drawing that names `after.png`; that part must not be copied.
        let p4 = "<w:p><w:r><w:t>Page4</w:t></w:r><w:r><w:drawing><a:blip xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rIdAfter\"/></w:drawing></w:r></w:p>";
        let p1 = "<w:p><w:r><w:t>Page1</w:t></w:r><w:r><w:drawing><a:blip xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rIdImage\"/></w:drawing></w:r><w:r><w:lastRenderedPageBreak/></w:r></w:p>";
        let body = bound_document(
            &[p1, &p(2), &p(3), p4],
            "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rIdHeader\"/><w:pgSz w:w=\"11907\" w:h=\"16840\"/></w:sectPr>",
        );
        write_zip(&source, &minimal_package(&body));

        assert!(prune_docx(&source, &target));
        let members = read_zip(&target);
        let document = String::from_utf8(members["word/document.xml"].clone()).expect("xml");
        assert!(document.contains("Page1"));
        assert!(document.contains("Page2"));
        assert!(document.contains("Page3"));
        assert!(!document.contains("Page4"), "page 4 is past the cut");
        assert!(document.contains("<w:sectPr>"), "the final section stays");
        assert!(members.contains_key("word/styles.xml"));
        assert!(
            members.contains_key("word/header1.xml"),
            "header kept for page 1"
        );
        assert!(members.contains_key("word/_rels/header1.xml.rels"));
        assert!(members.contains_key("word/media/logo.png"));
        assert!(members.contains_key("word/media/image1.png"));
        assert!(!members.contains_key("word/media/unused.png"));
        assert!(!members.contains_key("word/media/after.png"));
        assert!(!members.contains_key("word/vbaProject.bin"));
        let rels = String::from_utf8(members["word/_rels/document.xml.rels"].clone()).unwrap();
        assert!(rels.contains("styles.xml"));
        assert!(rels.contains("header1.xml"));
        assert!(rels.contains("media/image1.png"));
        assert!(!rels.contains("unused.png"));
        assert!(!rels.contains("vbaProject"));
        let types = String::from_utf8(members["[Content_Types].xml"].clone()).unwrap();
        assert!(types.contains("/word/header1.xml"));
        assert!(!types.contains("/word/vbaProject.bin"));
        assert!(types.contains("/word/document.xml"));
        let _ = std::fs::remove_dir_all(&folder);
    }

    #[test]
    fn keeps_a_table_whole_when_the_cut_falls_after_it() {
        let folder = test_folder("word-docx-table");
        let source = folder.join("table.docx");
        let target = folder.join("condensed.docx");
        let table = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Row that must stay whole</w:t><w:lastRenderedPageBreak/><w:lastRenderedPageBreak/><w:lastRenderedPageBreak/></w:r></w:p></w:tc></w:tr></w:tbl>";
        let body = bound_document(
            &[
                "<w:p><w:r><w:t>Before</w:t></w:r></w:p>",
                table,
                "<w:p><w:r><w:t>After the table</w:t></w:r></w:p>",
            ],
            "<w:sectPr/>",
        );
        write_zip(&source, &minimal_package(&body));
        assert!(prune_docx(&source, &target));
        let members = read_zip(&target);
        let document = String::from_utf8(members["word/document.xml"].clone()).unwrap();
        assert!(document.contains("Row that must stay whole"));
        assert!(document.contains("</w:tbl>"), "the table is not split");
        assert!(!document.contains("After the table"));
        let _ = std::fs::remove_dir_all(&folder);
    }

    #[test]
    fn keeps_page_break_before_and_explicit_breaks_as_boundaries() {
        let folder = test_folder("word-docx-breaks");
        let source = folder.join("breaks.docx");
        let target = folder.join("condensed.docx");
        let body = bound_document(
            &[
                "<w:p><w:r><w:t>One</w:t></w:r></w:p>",
                "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Two</w:t></w:r></w:p>",
                "<w:p><w:r><w:t>Three</w:t><w:br w:type=\"page\"/></w:r></w:p>",
                "<w:p><w:pPr><w:pageBreakBefore w:val=\"false\"/></w:pPr><w:r><w:t>Still page three</w:t></w:r><w:r><w:lastRenderedPageBreak/></w:r></w:p>",
                "<w:p><w:r><w:t>Dropped</w:t></w:r></w:p>",
            ],
            "<w:sectPr/>",
        );
        write_zip(&source, &minimal_package(&body));
        assert!(prune_docx(&source, &target));
        let members = read_zip(&target);
        let document = String::from_utf8(members["word/document.xml"].clone()).unwrap();
        assert!(document.contains("One"));
        assert!(document.contains("Two"));
        assert!(document.contains("Three"));
        assert!(document.contains("Still page three"));
        assert!(!document.contains("Dropped"));
        let _ = std::fs::remove_dir_all(&folder);
    }

    #[test]
    fn a_document_without_page_markers_is_cut_on_the_fallback_budget() {
        let folder = test_folder("word-docx-budget");
        let source = folder.join("long.docx");
        let target = folder.join("condensed.docx");
        let mut paragraphs = Vec::new();
        for index in 0..3000 {
            paragraphs.push(format!(
                "<w:p><w:r><w:t>Paragraph {index} with a little ordinary text in it.</w:t></w:r></w:p>"
            ));
        }
        let refs: Vec<&str> = paragraphs.iter().map(String::as_str).collect();
        write_zip(
            &source,
            &minimal_package(&bound_document(&refs, "<w:sectPr/>")),
        );
        assert!(prune_docx(&source, &target));
        let members = read_zip(&target);
        let document = String::from_utf8(members["word/document.xml"].clone()).unwrap();
        assert!(document.contains("Paragraph 0 "));
        assert!(!document.contains("Paragraph 2999 "));
        let parsed = Document::parse(&document).expect("the cut XML is well formed");
        assert_eq!(parsed.root_element().tag_name().name(), "document");
        let _ = std::fs::remove_dir_all(&folder);
    }

    #[test]
    fn malformed_packages_fall_back_to_the_original() {
        let folder = test_folder("word-docx-malformed");
        let not_zip = folder.join("fake.docx");
        std::fs::write(&not_zip, b"not a zip at all").expect("a file");
        assert!(!prune_docx(&not_zip, &folder.join("out.docx")));

        let missing_part = folder.join("missing.docx");
        write_zip(
            &missing_part,
            &[("[Content_Types].xml", b"<Types/>".to_vec())],
        );
        assert!(!prune_docx(&missing_part, &folder.join("out2.docx")));
        let _ = std::fs::remove_dir_all(&folder);
    }
}
