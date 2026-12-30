//! Word OOXML (`.docx`) condensing: keep the first few pages of `word/document.xml` plus the
//! styles and the media those pages reach; drop everything after the cut.
//!
//! The cut is made only between top-level body element children (`condense_document_xml`), so
//! a paragraph or table is never split. Page boundaries counted per top-level element
//! (`count_page_boundaries`): `w:lastRenderedPageBreak`, `w:br w:type="page"`,
//! `w:pageBreakBefore` (unless `w:val` is exactly `false`/`0`/`off`), and any `w:sectPr` start
//! tag (paragraph-level section breaks). The loop stops once a top-level element brings the
//! total to `PAGE_BOUNDARIES_TO_KEEP`, or characters/elements reach the fallback budgets; a
//! document with no markers is cut on those budgets, which over-extracts rather than ever
//! cutting page 1. CONTRACT: `prune_docx` returns `true` only when `opc::finish_package`
//! wrote `target`; `false` on any failure (malformed zip/XML/rels, missing
//! `word/document.xml`, no `body`, self-closing `body`, a required part over `XML_PART_CAP`,
//! or budget overrun), so `src/engines/office_condense/mod.rs::prepare_for_hover` falls back
//! to the original file. Local names are matched throughout (namespace prefixes ignored).

use super::opc::{
    close_tag_start, escape_xml, finish_package, internal_target, open_tag_end,
    referenced_ids_of_xml, relationships_for, rels_path_for, write_relationships, Package,
    Relationship, XML_PART_CAP,
};
use roxmltree::{Document, Node};
use std::collections::{HashMap, HashSet, VecDeque};
use std::path::Path;

/// Number of page boundaries the kept body must reach before the cut is made (the element
/// containing the boundary is kept whole, so the cut lands after a complete top-level block).
/// WHY 3: the hover shows page 1; pages 2 and 3 absorb layout differences and automatic breaks.
pub(crate) const PAGE_BOUNDARIES_TO_KEEP: usize = 3;
/// Fallback character budget, ORed with `PAGE_BOUNDARIES_TO_KEEP` and
/// `FALLBACK_ELEMENT_BUDGET`: approximate chars of kept top-level content (see the `GOTCHA` in
/// `condense_document_xml`). UNIT: Unicode scalar values (`chars().count()`). WHY: several
/// ordinary pages' worth, so a document with no page-break markers still keeps far past page 1.
const FALLBACK_CHAR_BUDGET: usize = 60_000;
/// Fallback top-level element-count budget, ORed with the other cut triggers: bounds documents
/// of many tiny or empty paragraphs (`elements` counts element children only, including the
/// one that reaches the limit).
const FALLBACK_ELEMENT_BUDGET: usize = 5_000;

/// Part names kept whenever present in the package, whether or not
/// `word/_rels/document.xml.rels` names them; queued for the same relationship closure as
/// every other kept part (so e.g. a theme's images follow). Absent names are skipped. Because
/// `kept` is consulted in the main-relationship loop (`kept.contains(&part)`), any main
/// relationship pointing at one of these parts is kept even if its kind is not
/// `is_word_auxiliary`.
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

/// Condense the `.docx` at `source` into `target`.
/// CONTRACT: `true` only when the condensed package was written (`opc::finish_package`);
/// `false` leaves `target` unwritten (`opc::write_package` removes its temp file on failure).
pub(crate) fn prune_docx(source: &Path, target: &Path) -> bool {
    prune_docx_inner(source, target).is_some()
}

fn prune_docx_inner(source: &Path, target: &Path) -> Option<()> {
    let mut package = Package::open(source)?;
    let document_xml = package.read_string("word/document.xml", XML_PART_CAP)?;
    let condensed_xml = condense_document_xml(&document_xml)?;

    // ORDER: seed `kept`/`modified` with word/document.xml, then by-name auxiliary parts, then
    // the main relationships, then the relationship closure, then `finish_package`.
    let mut kept: HashSet<String> = HashSet::new();
    let mut modified: HashMap<String, Vec<u8>> = HashMap::new();
    let mut queue: VecDeque<String> = VecDeque::new();

    kept.insert("word/document.xml".to_owned());
    modified.insert(
        "word/document.xml".to_owned(),
        condensed_xml.as_bytes().to_vec(),
    );

    let referenced_ids = referenced_ids_of_xml(&condensed_xml)?;

    // Auxiliary parts present by name are kept whole and queued for closure even when the
    // main relationship part does not name them; the main-rels loop below then keeps any
    // relationship whose target is already in `kept` (`kept.contains(&part)`). Absent names
    // are skipped.
    for name in WORD_AUX_PART_NAMES {
        if package.has(name) {
            include_part(name, &mut kept, &mut queue);
        }
    }
    // Theme parts kept by fixed name (theme1/theme2 only); theme3+ survive only when a kept
    // relationship reaches them.
    for theme in ["word/theme/theme1.xml", "word/theme/theme2.xml"] {
        if package.has(theme) {
            include_part(theme, &mut kept, &mut queue);
        }
    }

    // Main document relationships: keep external rels only when referenced by the condensed
    // document XML; keep internal rels when referenced, auxiliary by kind (`is_word_auxiliary`),
    // or pointing at a part already in `kept` (the by-name aux parts). Missing targets
    // (`!package.has`) are dropped even if referenced. Everything else — unreferenced
    // media/charts/OLE objects/VBA/custom XML, and headers/footers the kept XML does not
    // reference — is dropped.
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

    // Relationship closure: walk each queued kept part's `.rels` part (`?` fails the prune on a
    // malformed rels part). External rels are kept unconditionally; internal rels only when the
    // target exists in the original package. This carries a header's logo, a chart's embedded
    // workbook and a theme's images. Each popped part that has a rels part is rewritten into
    // `modified` and added to `kept` even when its list is empty or unchanged.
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

    finish_package(&mut package, &mut kept, &mut modified, target)
}

/// Add `part` to `kept` and queue it for its relationship closure; a part already in `kept`
/// is not queued twice, which keeps cyclic relationship walks finite.
fn include_part(part: &str, kept: &mut HashSet<String>, queue: &mut VecDeque<String>) {
    if kept.insert(part.to_owned()) {
        queue.push_back(part.to_owned());
    }
}

/// Whether a main `word/document.xml` relationship is a styles/layout auxiliary rather than
/// page content: local kind name (after the last `/`) is one of `styles`, `stylesWithEffects`,
/// `theme`, `themeOverride`, `fontTable`, `numbering`, `settings`, `webSettings`, `footnotes`,
/// `endnotes`, `comments`, `people`, or the resolved `target` part starts with `word/theme/`.
/// `target` is the resolved package part name, not the raw `Target`.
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

/// Rewrite `word/document.xml` to its first few pages: everything before the chosen cut is
/// copied byte-for-byte from `xml` (document root and body open tag unchanged), then, if the
/// final body-level `w:sectPr` starts at/after the cut, `\n` + that element's original bytes +
/// `\n`, then the bytes from `body`'s closing tag to EOF.
/// CONTRACT: `None` when XML does not parse, no `body` element exists, `body` is self-closing
/// (`close_tag_start`), or the body tag scans fail. Local names only (prefixes ignored).
/// The final body-level `sectPr` (last direct element child named `sectPr`) is never counted as
/// content: the loop breaks at it, so it is always kept even when earlier children are cut.
fn condense_document_xml(xml: &str) -> Option<String> {
    let document = Document::parse(xml).ok()?;
    let body = document
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == "body")?;
    let body_open_end = open_tag_end(xml, body)?;
    let body_close_start = close_tag_start(xml, body)?;

    // The last body-level `w:sectPr` carries page size, margins, headers and footers for the
    // section; the cut loop stops at it so it is always re-emitted, even when every child
    // before it is cut. Earlier/paragraph-level `sectPr` elements count as page boundaries.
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
            // GOTCHA: roxmltree `Node::text()` is `Some` for elements only when the first
            // child is a text node (returning that child's text), and for comment nodes too,
            // so `descendants()` double-counts a leading text run and adds comment text; a
            // conservative over-count for a fallback budget.
            characters += child
                .descendants()
                .filter_map(|node| node.text())
                .map(|text| text.chars().count())
                .sum::<usize>();
            boundaries += count_page_boundaries(&xml[range.clone()]);
        } else if let Some(text) = child.text() {
            characters += text.chars().count();
        }

        // The child that reaches any budget is kept whole: `cut_end` is set before the check.
        if boundaries >= PAGE_BOUNDARIES_TO_KEEP
            || characters >= FALLBACK_CHAR_BUDGET
            || elements >= FALLBACK_ELEMENT_BUDGET
        {
            break;
        }
    }

    let mut out = String::with_capacity(xml.len().min(2 * 1024 * 1024));
    out.push_str(&xml[..cut_end]);
    // Re-attach the final body-level `sectPr` (the loop broke before it); it is never part of
    // `cut_end`.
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

/// Count page boundaries inside one top-level body element's raw XML slice.
/// UNIT/CONTRACT: start tags are matched by local name only (prefix ignored):
/// `lastRenderedPageBreak` +1; `br` only with attribute `type="page"` (matches `w:type` too)
/// +1; `pageBreakBefore` +1 unless `val` is exactly `false`, `0` or `off`; any `sectPr` +1.
/// Closing tags count nothing. Multiple markers in one element all count (only ever
/// over-extracts).
fn count_page_boundaries(xml: &str) -> usize {
    let bytes = xml.as_bytes();
    let mut count = 0usize;
    let mut index = 0usize;
    while index < bytes.len() {
        if bytes[index] != b'<' {
            index += 1;
            continue;
        }
        // Skips comments, CDATA, processing instructions and `<!...>` declarations so their
        // contents are not read as tags.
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

/// Byte index just past the `>` of the tag starting at `start`, tracking `"`/`'` quotes so a
/// `>` inside an attribute value does not end the tag; `None` if no `>` is found.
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

/// Whether raw tag text `tag` has an attribute whose local name (after any `prefix:`) is
/// `name` and whose quoted value is exactly `value` (case-sensitive; `"` or `'` accepted).
/// GOTCHA: raw substring scan — it can false-positive on text inside another attribute's
/// quoted value that looks like ` name='value'`.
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

/// Synthetic minimal Word package parts shared outside this module: the legacy `.doc` reader
/// (`src/engines/office_condense/legacy_doc.rs::to_minimal_docx`) assembles its `.docx` from
/// these builders.
pub(crate) mod minimal {
    use super::*;

    /// `[Content_Types].xml` for a minimal Word package: fixed `rels`/`xml` defaults, one image
    /// default per known extension in `image_extensions` (sorted/deduped; only png/jpg/jpeg/gif/
    /// bmp/tif/tiff/emf/wmf are emitted, unknown extensions skipped), always overrides for
    /// `/word/document.xml` and `/word/styles.xml`, plus `/word/header1.xml` when `has_header`
    /// and `/word/footer1.xml` when `has_footer`.
    pub(crate) fn content_types(
        image_extensions: &[&str],
        has_header: bool,
        has_footer: bool,
    ) -> String {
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
             <Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>",
        );
        if has_header {
            out.push_str("<Override PartName=\"/word/header1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/>");
        }
        if has_footer {
            out.push_str("<Override PartName=\"/word/footer1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"/>");
        }
        out.push_str("</Types>");
        out
    }

    /// Package root relationships (`_rels/.rels`) for a minimal Word package: single
    /// `officeDocument` relationship `rId1` -> `word/document.xml`.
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

    /// `word/_rels/document.xml.rels` for a minimal Word package: `rIdStyles` -> `styles.xml`,
    /// then `rIdHeader` -> `header1.xml` if `has_header` and `rIdFooter` -> `footer1.xml` if
    /// `has_footer`, then one `image` relationship per `(id, target)` pair in order.
    pub(crate) fn document_relationships(
        image_ids: &[(String, String)],
        has_header: bool,
        has_footer: bool,
    ) -> String {
        let mut relationships = vec![Relationship {
            id: "rIdStyles".into(),
            kind: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
                .into(),
            target: "styles.xml".into(),
            external: false,
        }];
        if has_header {
            relationships.push(Relationship {
                id: "rIdHeader".into(),
                kind: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
                    .into(),
                target: "header1.xml".into(),
                external: false,
            });
        }
        if has_footer {
            relationships.push(Relationship {
                id: "rIdFooter".into(),
                kind: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
                    .into(),
                target: "footer1.xml".into(),
                external: false,
            });
        }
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

    /// Minimal `word/styles.xml` with docDefaults font `default_font` in `rFonts`
    /// ascii/hAnsi/eastAsia/cs and `w:sz`/`w:szCs` = `default_size_half_points`, plus a `Normal`
    /// paragraph style (`w:default="1"`). UNIT: `default_size_half_points` is half-points; the
    /// font name is XML-escaped by `escape_xml`.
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
        // Page 4 (dropped) names `rIdAfter`, which has no relationship; `word/media/after.png`
        // is an orphan member, so it must not be copied.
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
