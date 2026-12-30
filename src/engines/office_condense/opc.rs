//! Open Packaging Conventions (OPC) container reader/writer for OOXML packages: a zip
//! holding XML parts, their `.rels` relationship parts and the `[Content_Types].xml` table.
//!
//! A condensed package is built from parts of the original and nothing else: unchanged parts
//! (media, theme/style XML, auxiliary parts) are streamed from the original zip into the new
//! one as `OutputPart::Copy`, and only parts whose contents change (the main document, kept
//! relationship parts, `[Content_Types].xml`) are rewritten as `OutputPart::Bytes`. Only
//! entries the kept set reaches are copied; the rest of a large package is never decompressed.
//! CONTRACT: fallible helpers return `None` on malformed XML/rels, missing required parts, or
//! input over the caps below; a family pruner that hits `None` returns `false` so
//! `src/engines/office_condense/mod.rs::prepare_for_hover` falls back to the original file.

use crate::config::config::decode_budget_bytes;
use roxmltree::{Document, Node};
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::{self, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

/// Maximum number of zip members `Package::open` accepts (`archive.len() > MAX_ENTRIES` ->
/// `None`), blocking zip bombs and containers too large to walk for one hover.
const MAX_ENTRIES: usize = 50_000;
/// Largest XML part this module reads or parses; `Package::read_bytes` refuses a declared or
/// actual size above `cap`. UNIT: bytes (64 MiB).
pub(crate) const XML_PART_CAP: u64 = 64 * 1024 * 1024;

/// Ceiling on `package_budget()`. UNIT: uncompressed bytes (128 MiB); caps the configured
/// decode budget so a first-page copy whose kept media is a large video cannot become a
/// second copy of the file.
const MAX_PACKAGE_BYTES: u64 = 128 * 1024 * 1024;

/// Uncompressed-byte budget a condensed package may write: `decode_budget_bytes()` (read from
/// `CONFIG` per call, `src/config/config/defaults.rs::decode_budget_bytes`) capped by
/// `MAX_PACKAGE_BYTES`. Used by `write_package` (declared sizes before writing, actual bytes
/// while streaming) and by `src/engines/office_condense/legacy_doc.rs` (media and package
/// write budgets).
pub(crate) fn package_budget() -> u64 {
    decode_budget_bytes().min(MAX_PACKAGE_BYTES)
}

/// Declared uncompressed size of one zip member, from the central directory when the package
/// opens (`ZipFile::size`); used for budget pre-checks and to cap copy reads. Actual bytes are
/// checked separately on read (`Package::read_bytes`, `write_package`).
struct Member {
    size: u64,
}

/// OOXML package opened for lazy part reads; `indices` and `members` map validated part names
/// to zip entry index and declared size. No member data is read until `read_bytes` or
/// `write_package`.
pub(crate) struct Package {
    archive: ZipArchive<File>,
    indices: HashMap<String, usize>,
    members: HashMap<String, Member>,
}

impl Package {
    /// Open the package at `path`, reading only its zip directory (no member data
    /// decompressed).
    /// CONTRACT: `None` on unreadable/not-a-zip file, more than `MAX_ENTRIES` members, any
    /// member name failing `valid_part_name` (empty, leading `/`, backslash, or an empty/`.`/`..`
    /// segment), or a duplicate member name.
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

    /// Whether the package holds a member with this exact (case-sensitive) name.
    pub(crate) fn has(&self, name: &str) -> bool {
        self.indices.contains_key(name)
    }

    /// Declared uncompressed size of `name` from the central directory, `None` if the package
    /// does not hold it. UNIT: bytes.
    pub(crate) fn size(&self, name: &str) -> Option<u64> {
        self.members.get(name).map(|member| member.size)
    }

    /// A member's uncompressed bytes.
    /// CONTRACT: `None` if absent, declared size (`Member::size` or entry size) exceeds `cap`,
    /// a read error occurs, or actual bytes read exceed `cap` (reads at most `cap + 1` bytes
    /// to detect overflow). UNIT: `cap` in uncompressed bytes.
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

    /// A member's bytes as UTF-8 XML text with one leading UTF-8 BOM (`U+FEFF`) stripped.
    /// CONTRACT: `None` on `read_bytes` failure or invalid UTF-8.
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

/// One part of the condensed package: rewritten `Bytes` written from memory, or `Copy` streamed
/// unchanged from the original zip under the same member name.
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

/// Write `parts` into a zip at `target`, streaming `OutputPart::Copy` members through the
/// original archive without buffering them.
/// ORDER: pre-checks the declared-size total against `package_budget()` before creating the
/// temp file; validates each part name (`valid_part_name`) and re-enforces the budget while
/// writing to `target.with_extension("writing")`; renames to `target` only after
/// `ZipWriter::finish()` succeeds; removes the temp file on any failure, leaving an existing
/// `target` untouched.
/// CONTRACT: `None` if a part name fails `valid_part_name`, a `Copy` name is absent from the
/// package, declared sizes or actual written bytes exceed the budget (actual `Copy` bytes
/// are capped at `min(declared, remaining budget)`), or any zip I/O fails.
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

/// Whether `name` is a zip part name this module accepts and writes: non-empty, not starting
/// with `/`, no backslash, and every `/`-separated segment non-empty and not `.` or `..` (so
/// directory entries ending in `/` and double slashes are rejected).
fn valid_part_name(name: &str) -> bool {
    if name.is_empty() || name.starts_with('/') || name.contains('\\') {
        return false;
    }
    name.split('/')
        .all(|segment| !segment.is_empty() && segment != "." && segment != "..")
}

/// Relationship part path for `part`: `_rels/.rels` for the package root (`""`), else
/// `<dir>/_rels/<file>.rels` (root-level parts -> `_rels/<file>.rels`).
/// CONTRACT: `None` only when the derived path fails `valid_part_name`.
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

/// Resolve a relationship `Target` against `part`'s folder into a package-relative part name.
/// CONTRACT: a leading `/` makes `target` package-root absolute; otherwise `part`'s folder
/// segments are prepended (none for a root-level `part`); `""` and `.` segments are dropped;
/// `..` pops one segment and yields `None` if that would leave the package; `None` for an
/// empty target, a backslash in `target`, or a result with no segments. Does NOT check
/// `Relationship.external` (callers go through `internal_target`) or that the part exists.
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

/// One `<Relationship>` entry of a `.rels` part: `id` (`Id`), `kind` (`Type` URI), `target`
/// (raw `Target` string, unresolved), `external` (`TargetMode` equals `External` ignoring
/// ASCII case).
pub(crate) struct Relationship {
    pub(crate) id: String,
    pub(crate) kind: String,
    pub(crate) target: String,
    pub(crate) external: bool,
}

/// Parse a `.rels` part into its relationships.
/// CONTRACT: `None` on malformed XML, a root element whose local name is not `Relationships`,
/// or any `Relationship` child missing `Id`/`Type`/`Target`. Local names only (namespace
/// ignored); non-`Relationship` element children are skipped; `TargetMode="External"` matches
/// ASCII case-insensitively; a root with zero `Relationship` children returns `Some(vec![])`.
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

/// Serialize `relationships` as a `.rels` part: XML declaration plus a `Relationships` root
/// in the package relationships namespace, one self-closing `Relationship` per entry with
/// `Id`/`Type`/`Target` escaped by `escape_xml`, and `TargetMode="External"` only when
/// `external` is set (any other original TargetMode is lost on rewrite). No newlines between
/// elements or at EOF.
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
/// CONTRACT: a package with no relationship part for `part` yields `Some(vec![])`; `None`
/// when `rels_path_for` fails, the part is unreadable, over `XML_PART_CAP` or invalid UTF-8,
/// or `parse_relationships` refuses it.
pub(crate) fn relationships_for(package: &mut Package, part: &str) -> Option<Vec<Relationship>> {
    let name = rels_path_for(part)?;
    if !package.has(&name) {
        return Some(Vec::new());
    }
    let xml = package.read_string(&name, XML_PART_CAP)?;
    parse_relationships(&xml)
}

/// Relationship ids referenced by `node` and its descendants: values of every attribute whose
/// namespace URI contains `relationships` (e.g. `r:id`, `r:embed`, `r:link`), inserted
/// verbatim with no target or existence validation.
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

/// Package part name `relationship` points to, resolved against `part`; `None` for an external
/// relationship or a target `resolve_target` rejects/escapes the package. Does not check that
/// the target part exists in the package (callers call `Package::has`).
pub(crate) fn internal_target(part: &str, relationship: &Relationship) -> Option<String> {
    if relationship.external {
        return None;
    }
    resolve_target(part, &relationship.target)
}

/// Rewrite `[Content_Types].xml`, re-emitting only its `Default` and `Override` element
/// children: every `Default` is kept as-is, an `Override` only when
/// `PartName.trim_start_matches('/')` is in `kept` (original `PartName` spelling kept, all
/// values escaped by `escape_xml`). Output is freshly serialized (original formatting and
/// prefixes are not preserved).
/// CONTRACT: `None` on malformed XML, root local name != `Types`, or a `Default`/`Override`
/// missing `Extension`/`ContentType` or `PartName`/`ContentType` (even one that would have
/// been filtered out); other element children are dropped.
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

/// Parse `xml` and return `referenced_relationship_ids` of its root element; `None` on
/// malformed XML.
pub(crate) fn referenced_ids_of_xml(xml: &str) -> Option<HashSet<String>> {
    let document = Document::parse(xml).ok()?;
    Some(referenced_relationship_ids(document.root_element()))
}

/// Byte index just past the `>` ending `element`'s opening tag (or the `/>` of a self-closing
/// tag), scanned from `element.range().start`; tracks quotes (`"` or `'`) so a `>` inside an
/// attribute value does not end the tag. `None` if no `>` is found.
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

/// Byte index of the `<` starting `element`'s closing tag: `rfind` of `</<name>` (the name
/// read verbatim from the opening tag, prefix included) inside `element.range()`.
/// CONTRACT: `None` for a self-closing opening tag, an unterminated opening tag
/// (`open_tag_end`), or a range with no `</<name>` (prefix match only; the byte after the name
/// is not checked).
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

/// Assemble and write the condensed package from the kept part set and the rewritten parts.
/// ORDER: (1) `_rels/.rels` is required (`None` if absent/malformed); external root
/// relationships are kept unconditionally, internal ones only when their target is in `kept`
/// or is a `docProps/*` part that exists and is <= 1 MiB (promoted into `kept`); the rewritten
/// root rels are always stored in `modified` and `kept`. (2) `[Content_Types].xml` is required
/// and rewritten via `content_types_with_only` against `kept`. (3) Parts are emitted with
/// `[Content_Types].xml` first, then remaining `kept` names sorted: a name in `modified` is
/// written as `Bytes`, otherwise a member present in the package is written as `Copy`; kept
/// names that are neither modified nor present are silently skipped.
/// CONTRACT: `None` on missing/malformed required parts or when `write_package` fails.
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

/// Escape XML text for attribute values and element content: `&`, `<`, `>`, `"`, `'` become
/// `&amp;`, `&lt;`, `&gt;`, `&quot;`, `&apos;` (both quote styles always escaped).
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
