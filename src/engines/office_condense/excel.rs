//! Excel OOXML condensing: keep only the first worksheet, trimmed to the top-left window of
//! `<sheetData>` (`ROW_LIMIT` rows x `COLUMN_LIMIT` columns), plus workbook/relationship parts
//! it reaches.
//!
//! CONTRACT: removes non-first `<sheet>` entries from `xl/workbook.xml`; prunes `<definedName>`
//! entries scoped to another sheet (`localSheetId != "0"`) or referencing a removed sheet by
//! name; drops their relationships and parts (other sheets never copied); keeps workbook
//! auxiliary parts (`is_workbook_auxiliary`) and follows kept parts' relationships. Returns
//! `false`/`None` when a required part (workbook, first sheet, rels, content types) is missing
//! or malformed, so `src/engines/office_condense/mod.rs::prepare_for_hover` falls back to the
//! original file; malformed sheet XML alone is kept unchanged.
//! WHY: bounds a huge formatted used range (e.g. 100k empty styled rows) so page 1 renders
//! without laying out the whole sheet.

use super::opc::{
    close_tag_start, finish_package, internal_target, open_tag_end, referenced_ids_of_xml,
    relationships_for, rels_path_for, write_relationships, Package, XML_PART_CAP,
};
use roxmltree::{Document, Node};
use std::collections::{HashMap, HashSet, VecDeque};
use std::ops::Range;
use std::path::Path;

/// Rows of the first worksheet kept. The Office COM renderer's used-range export window is 128
/// rows (`src/engines/office_render/renderers.rs::PAGE_MAX_ROWS`); 200 leaves a margin while
/// keeping a huge used range small.
const ROW_LIMIT: usize = 200;
/// Columns kept per row. The Office COM renderer's used-range window is 64 columns
/// (`src/engines/office_render/renderers.rs::PAGE_MAX_COLUMNS`); 80 leaves a margin.
const COLUMN_LIMIT: usize = 80;

/// Condense the `.xlsx` at `source` into `target`; `true` if written, `false` on failure
/// (caller keeps original).
pub(crate) fn prune_xlsx(source: &Path, target: &Path) -> bool {
    prune_xlsx_inner(source, target).is_some()
}

fn prune_xlsx_inner(source: &Path, target: &Path) -> Option<()> {
    let mut package = Package::open(source)?;
    let workbook_xml = package.read_string("xl/workbook.xml", XML_PART_CAP)?;
    let first_sheet = first_sheet_of(&workbook_xml)?;
    let condensed_workbook = condense_workbook_xml(&workbook_xml, &first_sheet)?;
    let referenced_ids = referenced_ids_of_xml(&condensed_workbook)?;

    let mut kept: HashSet<String> = HashSet::new();
    let mut modified: HashMap<String, Vec<u8>> = HashMap::new();
    let mut queue: VecDeque<String> = VecDeque::new();

    kept.insert("xl/workbook.xml".to_owned());
    modified.insert(
        "xl/workbook.xml".to_owned(),
        condensed_workbook.into_bytes(),
    );

    for name in [
        "xl/sharedStrings.xml",
        "xl/styles.xml",
        "xl/theme/theme1.xml",
    ] {
        if package.has(name) {
            include_part(name, &mut kept, &mut queue);
        }
    }

    let main_rels_name = rels_path_for("xl/workbook.xml")?;
    let had_main_rels = package.has(&main_rels_name);
    let main_rels = relationships_for(&mut package, "xl/workbook.xml")?;
    let mut kept_main_rels = Vec::new();
    let mut sheet_part: Option<String> = None;
    for relationship in main_rels {
        if relationship.external {
            if referenced_ids.contains(&relationship.id) {
                kept_main_rels.push(relationship);
            }
            continue;
        }
        let Some(part) = internal_target("xl/workbook.xml", &relationship) else {
            continue;
        };
        if !package.has(&part) {
            continue;
        }
        if relationship.id == first_sheet.rel_id {
            sheet_part = Some(part.clone());
        }
        if referenced_ids.contains(&relationship.id)
            || is_workbook_auxiliary(&relationship.kind, &part)
            || kept.contains(&part)
        {
            include_part(&part, &mut kept, &mut queue);
            kept_main_rels.push(relationship);
        }
    }
    let sheet_part = sheet_part?;
    if had_main_rels || !kept_main_rels.is_empty() {
        modified.insert(
            main_rels_name.clone(),
            write_relationships(&kept_main_rels).into_bytes(),
        );
        kept.insert(main_rels_name);
    }

    // Trim the first worksheet's `<sheetData>` before following its rels; parts it still
    // references (drawings, tables, media) stay reachable through those rels.
    let sheet_xml = package.read_string(&sheet_part, XML_PART_CAP)?;
    let trimmed_sheet = condense_sheet_xml(&sheet_xml);
    if trimmed_sheet != sheet_xml {
        modified.insert(sheet_part.clone(), trimmed_sheet.into_bytes());
    }
    include_part(&sheet_part, &mut kept, &mut queue);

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

        if is_worksheet_part(&part) {
            // Worksheet/chartsheet rels also name comments, printer settings, etc. the page
            // does not show: keep only rels referenced by the kept sheet XML.
            let xml = package.read_string(&part, XML_PART_CAP)?;
            let ids = referenced_ids_of_xml(&xml)?;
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
                if package.has(&target_part) && ids.contains(&relationship.id) {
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

fn include_part(part: &str, kept: &mut HashSet<String>, queue: &mut VecDeque<String>) {
    if kept.insert(part.to_owned()) {
        queue.push_back(part.to_owned());
    }
}

/// Whether a workbook relationship part is auxiliary and kept even when not directly
/// referenced: relationship type suffix (`kind.rsplit('/').next()`) is sharedStrings, styles,
/// stylesWithEffects, theme, themeOverride, or metadata, or target is under `xl/theme/`.
fn is_workbook_auxiliary(kind: &str, target: &str) -> bool {
    let kind = kind.rsplit('/').next().unwrap_or(kind);
    matches!(
        kind,
        "sharedStrings" | "styles" | "stylesWithEffects" | "theme" | "themeOverride" | "metadata"
    ) || target.starts_with("xl/theme/")
}

/// Worksheet/chartsheet XML part (`xl/worksheets/*.xml` or `xl/chartsheets/*.xml`).
fn is_worksheet_part(part: &str) -> bool {
    (part.starts_with("xl/worksheets/") || part.starts_with("xl/chartsheets/"))
        && part.ends_with(".xml")
}

/// First `<sheet>` of a workbook's `<sheets>` list: its relationship id (`r:id`) and the names
/// of all other sheets (used to prune `<definedName>` entries referencing them).
struct FirstSheet {
    rel_id: String,
    removed_names: Vec<String>,
}

fn first_sheet_of(workbook_xml: &str) -> Option<FirstSheet> {
    let document = Document::parse(workbook_xml).ok()?;
    let sheets = document
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == "sheets")?;
    let mut sheets_iter = sheets
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == "sheet");
    let first = sheets_iter.next()?;
    let rel_id = relationship_id_attr(first)?;
    let mut removed_names = Vec::new();
    for other in sheets_iter {
        if let Some(name) = other.attribute("name") {
            removed_names.push(name.to_owned());
        }
    }
    Some(FirstSheet {
        rel_id,
        removed_names,
    })
}

/// Value of the `id` attribute in the `.../relationships` namespace (`r:id`), prefix-agnostic.
fn relationship_id_attr(node: Node) -> Option<String> {
    node.attributes()
        .find(|attribute| {
            attribute.name() == "id"
                && attribute
                    .namespace()
                    .is_some_and(|namespace| namespace.contains("relationships"))
        })
        .map(|attribute| attribute.value().to_owned())
}

/// Rewrite `xl/workbook.xml`: keep only the first `<sheet>` child of `<sheets>` and keep only
/// `<definedName>` elements with `localSheetId` absent or `"0"` whose lowercased text does not
/// reference a removed sheet (`<name>!` or `'<name>'!`, case-insensitive).
///
/// CONTRACT: returns `None` if the first sheet's byte range falls outside `<sheets>` inner bounds
/// or `splice` finds overlapping ranges; self-closing `<definedNames/>` is left unchanged.
fn condense_workbook_xml(workbook_xml: &str, first: &FirstSheet) -> Option<String> {
    let document = Document::parse(workbook_xml).ok()?;
    let sheets = document
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == "sheets")?;
    let first_sheet = sheets
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == "sheet")?;
    let sheets_open_end = open_tag_end(workbook_xml, sheets)?;
    let sheets_close_start = close_tag_start(workbook_xml, sheets)?;
    if first_sheet.range().start < sheets_open_end || first_sheet.range().end > sheets_close_start {
        return None;
    }

    let mut replacements = vec![(
        sheets_open_end..sheets_close_start,
        format!("\n{}\n", &workbook_xml[first_sheet.range()]),
    )];

    if let Some(defined_names) = document
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == "definedNames")
    {
        if let (Some(open_end), Some(close_start)) = (
            open_tag_end(workbook_xml, defined_names),
            close_tag_start(workbook_xml, defined_names),
        ) {
            let mut inner = String::new();
            for node in defined_names.children().filter(Node::is_element) {
                if node.tag_name().name() != "definedName" {
                    continue;
                }
                let scoped_away = node
                    .attribute("localSheetId")
                    .is_some_and(|value| value != "0");
                let text = node.text().unwrap_or_default().to_lowercase();
                let references_removed = first.removed_names.iter().any(|name| {
                    let lowered = name.to_lowercase();
                    text.contains(&format!("'{}'!", lowered))
                        || text.contains(&format!("{}!", lowered))
                });
                if !scoped_away && !references_removed {
                    inner.push('\n');
                    inner.push_str(&workbook_xml[node.range()]);
                }
            }
            if !inner.is_empty() {
                inner.push('\n');
            }
            replacements.push((open_end..close_start, inner));
        }
    }

    splice(workbook_xml, replacements)
}

/// Trim `<sheetData>` inner content to the first `ROW_LIMIT` `<row>` children, each via
/// `trim_row`. Bytes outside `<sheetData>` (page setup, cols, merges, drawings, tables) are
/// preserved verbatim.
///
/// CONTRACT: returns `sheet_xml.to_owned()` unchanged on XML parse failure, missing
/// `<sheetData>`, or missing open/close tag bounds.
fn condense_sheet_xml(sheet_xml: &str) -> String {
    let Ok(document) = Document::parse(sheet_xml) else {
        return sheet_xml.to_owned();
    };
    let Some(sheet_data) = document
        .descendants()
        .find(|node| node.is_element() && node.tag_name().name() == "sheetData")
    else {
        return sheet_xml.to_owned();
    };
    let (Some(open_end), Some(close_start)) = (
        open_tag_end(sheet_xml, sheet_data),
        close_tag_start(sheet_xml, sheet_data),
    ) else {
        return sheet_xml.to_owned();
    };

    let mut rows_xml = String::new();
    for row in sheet_data
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == "row")
        .take(ROW_LIMIT)
    {
        let row_xml = trim_row(sheet_xml, row);
        rows_xml.push('\n');
        rows_xml.push_str(&row_xml);
    }

    let mut out = String::with_capacity(sheet_xml.len().min(1024 * 1024));
    out.push_str(&sheet_xml[..open_end]);
    out.push_str(&rows_xml);
    out.push('\n');
    out.push_str(&sheet_xml[close_start..]);
    out
}

/// Row XML with `<c>` cells whose column (`r` attr, else previous column + 1) exceeds
/// `COLUMN_LIMIT` removed. Returns the original slice when no cell is dropped or row tags are
/// malformed.
///
/// GOTCHA: when any cell is dropped, only `<c>` children are re-emitted; other row children
/// outside the kept cell ranges are lost too.
fn trim_row(xml: &str, row: Node) -> String {
    let mut kept_ranges: Vec<Range<usize>> = Vec::new();
    let mut dropped_any = false;
    let mut next_column = 0usize;

    for cell in row
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == "c")
    {
        let column = cell
            .attribute("r")
            .and_then(column_of_cell_reference)
            .unwrap_or(next_column + 1);
        next_column = column;
        if column <= COLUMN_LIMIT {
            kept_ranges.push(cell.range());
        } else {
            dropped_any = true;
        }
    }

    let row_range = row.range();
    if !dropped_any {
        return xml[row_range].to_owned();
    }
    let Some(open_end) = open_tag_end(xml, row) else {
        return xml[row_range].to_owned();
    };
    let Some(close_start) = close_tag_start(xml, row) else {
        return xml[row_range].to_owned();
    };
    let mut out = String::new();
    out.push_str(&xml[row_range.start..open_end]);
    for range in kept_ranges {
        out.push_str(&xml[range]);
    }
    out.push_str(&xml[close_start..row_range.end]);
    out
}

/// 1-based column number from a cell reference's leading ASCII letters (`A`=1, `Z`=26,
/// `AA`=27); `None` if there are no leading letters or base-26 overflows. Stops at the first
/// non-letter (row digits ignored).
fn column_of_cell_reference(reference: &str) -> Option<usize> {
    let mut column = 0usize;
    let mut letters = 0usize;
    for character in reference.chars() {
        if character.is_ascii_alphabetic() {
            column = column
                .checked_mul(26)?
                .checked_add((character.to_ascii_uppercase() as u8 - b'A' + 1) as usize)?;
            letters += 1;
        } else {
            break;
        }
    }
    (letters > 0).then_some(column)
}

/// Replace byte ranges of `xml` with replacement strings, sorted by start offset.
///
/// CONTRACT: returns `None` if ranges overlap or fall outside `xml`; otherwise concatenates
/// unchanged gaps + replacements + tail.
fn splice(xml: &str, mut replacements: Vec<(Range<usize>, String)>) -> Option<String> {
    replacements.sort_by_key(|(range, _)| range.start);
    for pair in replacements.windows(2) {
        if pair[0].0.end > pair[1].0.start {
            return None;
        }
    }
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0usize;
    for (range, replacement) in replacements {
        if range.start < cursor || range.end > xml.len() {
            return None;
        }
        out.push_str(&xml[cursor..range.start]);
        out.push_str(&replacement);
        cursor = range.end;
    }
    out.push_str(&xml[cursor..]);
    Some(out)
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

    fn cell_reference(column: usize, row: usize) -> String {
        let mut column = column;
        let mut letters = String::new();
        while column > 0 {
            let remainder = (column - 1) % 26;
            letters.insert(0, (b'A' + remainder as u8) as char);
            column = (column - 1) / 26;
        }
        format!("{letters}{row}")
    }

    fn sheet_xml() -> String {
        let mut rows = String::new();
        for row_number in 1..=220 {
            rows.push_str(&format!("<row r=\"{row_number}\">"));
            for column in 1..=85 {
                let reference = cell_reference(column, row_number);
                rows.push_str(&format!("<c r=\"{reference}\"><v>{column}</v></c>"));
            }
            rows.push_str("</row>");
        }
        format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
             <worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" \
             xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\
             <sheetData>{rows}</sheetData>\
             <drawing r:id=\"rIdDrawing\"/>\
             <pageSetup orientation=\"landscape\"/>\
             </worksheet>"
        )
    }

    fn fixture_members() -> Vec<(&'static str, Vec<u8>)> {
        let workbook = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="First" sheetId="1" r:id="rIdSheet1"/><sheet name="Second" sheetId="2" r:id="rIdSheet2"/></sheets>
<definedNames>
<definedName name="firstArea">First!$A$1:$D$10</definedName>
<definedName name="secondArea">Second!$A$1</definedName>
<definedName name="scopedAway" localSheetId="1">First!$B$2</definedName>
<definedName name="scopedHere" localSheetId="0">First!$C$3</definedName>
</definedNames>
</workbook>"#.as_bytes().to_vec();
        vec![
            (
                "[Content_Types].xml",
                br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>"#
                    .to_vec(),
            ),
            (
                "_rels/.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#
                    .to_vec(),
            ),
            ("xl/workbook.xml", workbook),
            (
                "xl/_rels/workbook.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdSheet1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rIdSheet2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
<Relationship Id="rIdShared" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
</Relationships>"#
                    .to_vec(),
            ),
            ("xl/worksheets/sheet1.xml", sheet_xml().into_bytes()),
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>
</Relationships>"#
                    .to_vec(),
            ),
            (
                "xl/worksheets/sheet2.xml",
                br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData></worksheet>"#
                    .to_vec(),
            ),
            (
                "xl/drawings/drawing1.xml",
                br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>"#
                    .to_vec(),
            ),
            (
                "xl/drawings/_rels/drawing1.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>"#
                    .to_vec(),
            ),
            (
                "xl/sharedStrings.xml",
                br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>First</t></si></sst>"#
                    .to_vec(),
            ),
            (
                "xl/styles.xml",
                br#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#
                    .to_vec(),
            ),
            (
                "xl/theme/theme1.xml",
                br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"/>"#
                    .to_vec(),
            ),
            (
                "xl/comments1.xml",
                br#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#
                    .to_vec(),
            ),
            ("xl/media/image1.png", vec![0x89, b'P', b'N', b'G', 1]),
            ("xl/media/sheet2.png", vec![0x89, b'P', b'N', b'G', 2]),
        ]
    }

    #[test]
    fn keeps_the_first_sheet_trimmed_and_drops_the_other_sheets() {
        let folder = test_folder("xlsx-first-sheet");
        let source = folder.join("book.xlsx");
        let target = folder.join("condensed.xlsx");
        write_zip(&source, &fixture_members());

        assert!(prune_xlsx(&source, &target));
        let members = read_zip(&target);

        let workbook = String::from_utf8(members["xl/workbook.xml"].clone()).expect("xml");
        assert_eq!(workbook.matches("<sheet ").count(), 1);
        assert!(workbook.contains("name=\"First\""));
        assert!(!workbook.contains("name=\"Second\""));
        assert!(workbook.contains("firstArea"));
        assert!(!workbook.contains("secondArea"));
        assert!(!workbook.contains("scopedAway"));
        assert!(workbook.contains("scopedHere"));

        let sheet = String::from_utf8(members["xl/worksheets/sheet1.xml"].clone()).unwrap();
        let parsed = Document::parse(&sheet).expect("valid sheet XML");
        let sheet_data = parsed
            .descendants()
            .find(|node| node.is_element() && node.tag_name().name() == "sheetData")
            .expect("sheetData");
        let rows: Vec<_> = sheet_data
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "row")
            .collect();
        assert_eq!(rows.len(), ROW_LIMIT);
        let cells: Vec<_> = rows[0]
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "c")
            .collect();
        assert_eq!(cells.len(), COLUMN_LIMIT);
        assert!(
            !sheet.contains("r=\"CH1\""),
            "columns past the window are dropped"
        );
        assert!(
            !sheet.contains("r=\"A201\""),
            "rows past the window are dropped"
        );
        assert!(sheet.contains("<drawing r:id=\"rIdDrawing\"/>"));
        assert!(sheet.contains("pageSetup"));

        assert!(members.contains_key("xl/worksheets/sheet1.xml"));
        assert!(!members.contains_key("xl/worksheets/sheet2.xml"));
        assert!(members.contains_key("xl/sharedStrings.xml"));
        assert!(members.contains_key("xl/styles.xml"));
        assert!(members.contains_key("xl/theme/theme1.xml"));
        assert!(members.contains_key("xl/drawings/drawing1.xml"));
        assert!(members.contains_key("xl/media/image1.png"));
        assert!(!members.contains_key("xl/comments1.xml"));
        assert!(!members.contains_key("xl/media/sheet2.png"));

        let rels = String::from_utf8(members["xl/_rels/workbook.xml.rels"].clone()).unwrap();
        assert!(rels.contains("sheet1.xml"));
        assert!(!rels.contains("sheet2.xml"));
        assert!(rels.contains("sharedStrings.xml"));

        let sheet_rels =
            String::from_utf8(members["xl/worksheets/_rels/sheet1.xml.rels"].clone()).unwrap();
        assert!(sheet_rels.contains("drawing1.xml"));
        assert!(!sheet_rels.contains("comments1.xml"));

        let types = String::from_utf8(members["[Content_Types].xml"].clone()).unwrap();
        assert!(types.contains("/xl/worksheets/sheet1.xml"));
        assert!(!types.contains("/xl/worksheets/sheet2.xml"));
        let _ = std::fs::remove_dir_all(&folder);
    }

    #[test]
    fn a_workbook_without_a_worksheet_falls_back_to_the_original() {
        let folder = test_folder("xlsx-malformed");
        let source = folder.join("empty.xlsx");
        let mut members = fixture_members();
        members.retain(|(name, _)| *name != "xl/workbook.xml");
        members.push((
            "xl/workbook.xml",
            br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>"#.to_vec(),
        ));
        write_zip(&source, &members);
        assert!(!prune_xlsx(&source, &folder.join("out.xlsx")));
        let _ = std::fs::remove_dir_all(&folder);
    }

    #[test]
    fn cell_references_name_columns() {
        assert_eq!(column_of_cell_reference("A1"), Some(1));
        assert_eq!(column_of_cell_reference("Z9"), Some(26));
        assert_eq!(column_of_cell_reference("AA10"), Some(27));
        assert_eq!(column_of_cell_reference("CH1"), Some(86));
        assert_eq!(column_of_cell_reference("12"), None);
    }
}
