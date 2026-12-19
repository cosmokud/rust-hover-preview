//! Reading and writing the Open Packaging Conventions (OPC) container that OOXML documents
//! are: a zip holding XML parts, their relationship parts and the content-types table.
//!
//! A condensed package is built from the parts of the original and nothing else: XML parts
//! that are kept unchanged are streamed from the original zip into the new one, and only
//! the handful of parts whose contents change (the main document, relationship parts and
//! the content-types table) are edited. Only entries the kept content reaches are copied;
//! the rest of a large package is never decompressed.

use crate::config::config::decode_budget_bytes;
use roxmltree::{Document, Node};
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::{self, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

/// The most entries a package may hold before this reader gives up on it as a zip bomb or
/// a container too large to walk for one hover.
const MAX_ENTRIES: usize = 50_000;
/// The largest XML part this module will parse or edit. Document, sheet and relationship
/// parts of a first-pages copy are far below this; a part past it is one whose pages are
/// not small enough to make a useful condensed copy from.
pub(crate) const XML_PART_CAP: u64 = 64 * 1024 * 1024;

/// The largest number of uncompressed bytes a condensed package may carry. It is bounded by
/// the configured decode budget and by a ceiling of this module's own, so a first-page copy
/// whose kept media happens to be a large video does not become a second copy of the file.
const MAX_PACKAGE_BYTES: u64 = 128 * 1024 * 1024;

/// The bytes a condensed package may write, keeping a package's kept content within both
/// the app's decode budget and this module's own ceiling.
pub(crate) fn package_budget() -> u64 {
    decode_budget_bytes().min(MAX_PACKAGE_BYTES)
}

/// What a package member's own bytes looked like when the archive was opened.
struct Member {
    size: u64,
}

/// An OOXML package opened for reading a few parts at a time.
pub(crate) struct Package {
    archive: ZipArchive<File>,
    indices: HashMap<String, usize>,
    members: HashMap<String, Member>,
}

impl Package {
    /// Open the package at `path`, reading only its zip directory. A container with no
    /// central directory, duplicate member names or an implausible number of members is
    /// refused rather than guessed at.
    pub(crate) fn open(path: &Path) -> Option<Self> {
        let file = File::open(path).ok()?;
        let mut archive = ZipArchive::new(file).ok()?;
        if archive.len() > MAX_ENTRIES {
            return None;
        }

        let mut indices = HashMap::new();
        let mut members = HashMap::new();
        for index in 0..archive.len() {
            let entry = archive.by_index_raw(index).ok()?;
            let name = entry.name().to_string();
            if !valid_part_name(&name) || indices.contains_key(&name) {
                return None;
            }
            indices.insert(name.clone(), index);
            members.insert(name, Member { size: entry.size() });
        }

        Some(Self {
            archive,
            indices,
            members,
        })
    }

    /// Whether the package holds a member with this exact name.
    pub(crate) fn has(&self, name: &str) -> bool {
        self.indices.contains_key(name)
    }

    /// The declared uncompressed size of a member, if the package holds it.
    pub(crate) fn size(&self, name: &str) -> Option<u64> {
        self.members.get(name).map(|member| member.size)
    }

    /// A member's uncompressed bytes, read only when its declared size fits `cap` and the
    /// bytes actually read fit it as well.
    pub(crate) fn read_bytes(&mut self, name: &str, cap: u64) -> Option<Vec<u8>> {
        let index = *self.indices.get(name)?;
        if self
            .members
            .get(name)
            .is_some_and(|member| member.size > cap)
        {
            return None;
        }
        let entry = self.archive.by_index(index).ok()?;
        if entry.size() > cap {
            return None;
        }
        let mut bytes = Vec::new();
        entry
            .take(cap.saturating_add(1))
            .read_to_end(&mut bytes)
            .ok()?;
        (bytes.len() as u64 <= cap).then_some(bytes)
    }

    /// A member's bytes as UTF-8 XML text, with a UTF-8 byte-order mark removed.
    pub(crate) fn read_string(&mut self, name: &str, cap: u64) -> Option<String> {
        let bytes = self.read_bytes(name, cap)?;
        let text = String::from_utf8(bytes).ok()?;
        Some(
            text.strip_prefix('\u{FEFF}')
                .unwrap_or(text.as_str())
                .to_owned(),
        )
    }
}

/// One part of the condensed package: new bytes to write, or a member to copy from the
/// original package under its own name.
pub(crate) enum OutputPart {
    Bytes { name: String, bytes: Vec<u8> },
    Copy { name: String },
}

impl OutputPart {
    pub(crate) fn bytes(name: impl Into<String>, bytes: Vec<u8>) -> Self {
        Self::Bytes {
            name: name.into(),
            bytes,
        }
    }

    pub(crate) fn copy(name: impl Into<String>) -> Self {
        Self::Copy { name: name.into() }
    }

    fn name(&self) -> &str {
        match self {
            Self::Bytes { name, .. } | Self::Copy { name } => name,
        }
    }
}

/// Write `parts` into a zip at `target`, streaming copied members without holding them in
/// memory. A partial file left by an error is removed and the finished file is moved into
/// place under its own name only after the zip is complete.
pub(crate) fn write_package(
    package: &mut Package,
    target: &Path,
    parts: Vec<OutputPart>,
) -> Option<()> {
    let budget = package_budget();
    let mut declared = 0u64;
    for part in &parts {
        let size = match part {
            OutputPart::Bytes { bytes, .. } => bytes.len() as u64,
            OutputPart::Copy { name } => package.size(name)?,
        };
        declared = declared.checked_add(size)?;
        if declared > budget {
            return None;
        }
    }

    let writing = target.with_extension("writing");
    let _ = std::fs::remove_file(&writing);
    let result = (|| -> Option<()> {
        let file = File::create(&writing).ok()?;
        let mut writer = ZipWriter::new(file);
        let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        let mut written_total = 0u64;

        for part in parts {
            let name = part.name();
            if !valid_part_name(name) {
                return None;
            }
            writer.start_file(name, options).ok()?;
            match part {
                OutputPart::Bytes { bytes, .. } => {
                    written_total = written_total.checked_add(bytes.len() as u64)?;
                    if written_total > budget {
                        return None;
                    }
                    writer.write_all(&bytes).ok()?;
                }
                OutputPart::Copy { name } => {
                    let index = *package.indices.get(&name)?;
                    let expected = package.members.get(&name)?.size;
                    let entry = package.archive.by_index(index).ok()?;
                    let remaining = budget.saturating_sub(written_total);
                    let cap = expected.min(remaining);
                    let mut limited = entry.take(cap.saturating_add(1));
                    let copied = io::copy(&mut limited, &mut writer).ok()?;
                    if copied > cap || copied > remaining {
                        return None;
                    }
                    written_total = written_total.checked_add(copied)?;
                }
            }
        }

        writer.finish().ok()?;
        std::fs::rename(&writing, target).ok()?;
        Some(())
    })();

    if result.is_none() {
        let _ = std::fs::remove_file(&writing);
    }
    result
}

/// A part name a zip may carry and this module will write: relative, forward-slash
/// separated, with no empty, `.` or `..` segment and no backslash.
fn valid_part_name(name: &str) -> bool {
    if name.is_empty() || name.starts_with('/') || name.contains('\\') {
        return false;
    }
    name.split('/')
        .all(|segment| !segment.is_empty() && segment != "." && segment != "..")
}

/// The relationship part that belongs to `part`: `_rels/.rels` for the package root and
/// `<dir>/_rels/<file>.rels` for any other part.
pub(crate) fn rels_path_for(part: &str) -> Option<String> {
    if part.is_empty() {
        return Some("_rels/.rels".to_owned());
    }
    let (folder, file) = match part.rsplit_once('/') {
        Some((folder, file)) => (folder, file),
        None => ("", part),
    };
    let rels = if folder.is_empty() {
        format!("_rels/{file}.rels")
    } else {
        format!("{folder}/_rels/{file}.rels")
    };
    valid_part_name(&rels).then_some(rels)
}

/// The package path a relationship's `Target` names, resolved against `part`'s folder.
/// External targets and paths that would leave the package answer `None`.
pub(crate) fn resolve_target(part: &str, target: &str) -> Option<String> {
    if target.is_empty() || target.contains('\\') {
        return None;
    }
    let mut segments: Vec<&str> = Vec::new();
    if !target.starts_with('/') {
        if let Some((folder, _)) = part.rsplit_once('/') {
            for segment in folder.split('/') {
                if !segment.is_empty() {
                    segments.push(segment);
                }
            }
        }
    }
    for segment in target.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop()?;
            }
            other => segments.push(other),
        }
    }
    (!segments.is_empty()).then(|| segments.join("/"))
}

/// One relationship in a `.rels` part.
pub(crate) struct Relationship {
    pub(crate) id: String,
    pub(crate) kind: String,
    pub(crate) target: String,
    pub(crate) external: bool,
}

/// Parse a relationship part. A part that is not valid XML or lacks its `Relationship`
/// elements is refused rather than treated as an empty list.
pub(crate) fn parse_relationships(xml: &str) -> Option<Vec<Relationship>> {
    let document = Document::parse(xml).ok()?;
    let root = document.root_element();
    if root.tag_name().name() != "Relationships" {
        return None;
    }
    let mut relationships = Vec::new();
    for node in root.children().filter(Node::is_element) {
        if node.tag_name().name() != "Relationship" {
            continue;
        }
        let id = node.attribute("Id")?.to_owned();
        let kind = node.attribute("Type")?.to_owned();
        let target = node.attribute("Target")?.to_owned();
        let external = node
            .attribute("TargetMode")
            .is_some_and(|mode| mode.eq_ignore_ascii_case("External"));
        relationships.push(Relationship {
            id,
            kind,
            target,
            external,
        });
    }
    Some(relationships)
}

/// Write a relationship part from `relationships`.
pub(crate) fn write_relationships(relationships: &[Relationship]) -> String {
    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
    );
    for relationship in relationships {
        xml.push_str("<Relationship Id=\"");
        xml.push_str(&escape_xml(&relationship.id));
        xml.push_str("\" Type=\"");
        xml.push_str(&escape_xml(&relationship.kind));
        xml.push_str("\" Target=\"");
        xml.push_str(&escape_xml(&relationship.target));
        xml.push('"');
        if relationship.external {
            xml.push_str(" TargetMode=\"External\"");
        }
        xml.push_str("/>");
    }
    xml.push_str("</Relationships>");
    xml
}

/// Read and parse the relationship part belonging to `part` (`""` for the package root).
/// A package part with no relationship part is an empty list; a malformed one is `None`.
pub(crate) fn relationships_for(package: &mut Package, part: &str) -> Option<Vec<Relationship>> {
    let name = rels_path_for(part)?;
    if !package.has(&name) {
        return Some(Vec::new());
    }
    let xml = package.read_string(&name, XML_PART_CAP)?;
    parse_relationships(&xml)
}

/// The relationship ids referenced by the XML element (or any descendant attribute in the
/// officeDocument relationships namespace).
pub(crate) fn referenced_relationship_ids(node: Node) -> HashSet<String> {
    let mut ids = HashSet::new();
    for descendant in node.descendants() {
        for attribute in descendant.attributes() {
            let is_relationship = attribute
                .namespace()
                .is_some_and(|namespace| namespace.contains("relationships"));
            if is_relationship {
                ids.insert(attribute.value().to_owned());
            }
        }
    }
    ids
}

/// A relationship id's target part name for `relationships`, if it is internal and stays
/// inside the package.
pub(crate) fn internal_target(part: &str, relationship: &Relationship) -> Option<String> {
    if relationship.external {
        return None;
    }
    resolve_target(part, &relationship.target)
}

/// Rewrite `[Content_Types].xml` so its overrides name only parts in `kept`. The default
/// extension declarations are kept as they are; an override for a dropped part is removed.
pub(crate) fn content_types_with_only(xml: &str, kept: &HashSet<String>) -> Option<String> {
    let document = Document::parse(xml).ok()?;
    let root = document.root_element();
    if root.tag_name().name() != "Types" {
        return None;
    }
    let mut out = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">",
    );
    for node in root.children().filter(Node::is_element) {
        match node.tag_name().name() {
            "Default" => {
                let extension = node.attribute("Extension")?;
                let content_type = node.attribute("ContentType")?;
                out.push_str("<Default Extension=\"");
                out.push_str(&escape_xml(extension));
                out.push_str("\" ContentType=\"");
                out.push_str(&escape_xml(content_type));
                out.push_str("\"/>");
            }
            "Override" => {
                let part_name = node.attribute("PartName")?;
                let content_type = node.attribute("ContentType")?;
                let part = part_name.trim_start_matches('/');
                if kept.contains(part) {
                    out.push_str("<Override PartName=\"");
                    out.push_str(&escape_xml(part_name));
                    out.push_str("\" ContentType=\"");
                    out.push_str(&escape_xml(content_type));
                    out.push_str("\"/>");
                }
            }
            _ => {}
        }
    }
    out.push_str("</Types>");
    Some(out)
}

/// The relationship ids referenced by the XML document's attributes (relationship namespace
/// attributes such as `r:id`, `r:embed` and `r:link`).
pub(crate) fn referenced_ids_of_xml(xml: &str) -> Option<HashSet<String>> {
    let document = Document::parse(xml).ok()?;
    Some(referenced_relationship_ids(document.root_element()))
}

/// Where the opening tag of `element` ends (just past its `>`), respecting quoted
/// attributes so a `>` inside an attribute value is not taken for the tag end.
pub(crate) fn open_tag_end(xml: &str, element: Node) -> Option<usize> {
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
pub(crate) fn close_tag_start(xml: &str, element: Node) -> Option<usize> {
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

/// Write the package once the kept parts and modified XML parts are known: root
/// relationships and document properties are filtered against the kept set, content types
/// are rewritten to name only parts that remain, and the zip is written under `target`.
pub(crate) fn finish_package(
    package: &mut Package,
    kept: &mut HashSet<String>,
    modified: &mut HashMap<String, Vec<u8>>,
    target: &Path,
) -> Option<()> {
    let root_rels_name = "_rels/.rels";
    if !package.has(root_rels_name) {
        return None;
    }
    let root_rels = relationships_for(package, "")?;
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

    let content_types_name = "[Content_Types].xml";
    if !package.has(content_types_name) {
        return None;
    }
    let content_types = package.read_string(content_types_name, XML_PART_CAP)?;
    let rewritten_types = content_types_with_only(&content_types, kept)?;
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

    write_package(package, target, parts)
}

/// XML text escaping for an attribute or element content.
pub(crate) fn escape_xml(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for character in text.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            other => out.push(other),
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn resolves_relationship_targets_against_the_source_folder() {
        assert_eq!(
            resolve_target("word/document.xml", "media/image1.png").as_deref(),
            Some("word/media/image1.png")
        );
        assert_eq!(
            resolve_target("word/document.xml", "../customXml/item1.xml").as_deref(),
            Some("customXml/item1.xml")
        );
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "../slideLayouts/slideLayout1.xml").as_deref(),
            Some("ppt/slideLayouts/slideLayout1.xml")
        );
        assert_eq!(
            resolve_target("word/document.xml", "/word/styles.xml").as_deref(),
            Some("word/styles.xml")
        );
        assert_eq!(
            resolve_target("word/document.xml", "../../escape.xml"),
            None
        );
    }

    #[test]
    fn relationship_parts_round_trip() {
        let relationships = vec![Relationship {
            id: "rId1".into(),
            kind: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
                .into(),
            target: "styles.xml".into(),
            external: false,
        }];
        let xml = write_relationships(&relationships);
        let parsed = parse_relationships(&xml).expect("parsed relationships");
        assert_eq!(parsed.len(), 1);
        assert_eq!(parsed[0].id, "rId1");
        assert_eq!(parsed[0].target, "styles.xml");
    }

    #[test]
    fn relationship_parts_keep_external_targets_apart() {
        let xml = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId1" Type="hyperlink" Target="https://example.invalid/" TargetMode="External"/>
        </Relationships>"#;
        let parsed = parse_relationships(xml).expect("parsed relationships");
        assert!(parsed[0].external);
    }

    #[test]
    fn content_types_drop_only_the_dropped_parts_overrides() {
        let xml = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="xml" ContentType="application/xml"/>
            <Override PartName="/word/document.xml" ContentType="document"/>
            <Override PartName="/word/header1.xml" ContentType="header"/>
        </Types>"#;
        let kept: HashSet<String> = ["word/document.xml".to_owned()].into_iter().collect();
        let rewritten = content_types_with_only(xml, &kept).expect("rewritten");
        assert!(rewritten.contains("/word/document.xml"));
        assert!(!rewritten.contains("/word/header1.xml"));
        assert!(rewritten.contains("Extension=\"xml\""));
    }
}
