//! Whether a DXF holds geometry f3d can draw: the body half of the model claim for `.dxf`
//! (`src/formats/model_formats.rs::claims_content`: `src/formats/model_formats.rs::ascii_dxf` front
//! match AND `is_3d`); also the discriminator between f3d and the render engine
//! (`src/formats/routing.rs::{claim_models, claim_libre}`).
//!
//! GOTCHA: f3d reads DXF through Assimp's importer, ASCII only, and only meshes: a `3DFACE`, or a
//! `POLYLINE` whose group-70 flags include 8 (3D polyline), 16 (3D mesh) or 64 (polyface mesh).
//! `LWPOLYLINE`, `ARC`, `CIRCLE`, `TEXT`/`MTEXT`, `DIMENSION`, `HATCH`, `SPLINE`, `ELLIPSE`, 2D
//! `POLYLINE`, and ACIS solids (`3DSOLID`, `BODY`, `REGION`, `SURFACE`, unreadable by the importer)
//! draw nothing in f3d while the render engine imports the whole sheet, so the file's contents —
//! not its name — decide the route.
//!
//! CONTRACT: scans group-code pairs, never raw text (a `TEXT` value or layer name spelled
//! `3DFACE` is not an entity). Bounded on the routing path (`src/formats/model_formats.rs::claims_content`):
//! reads at most `SCAN_BYTES` (256 KiB) and parses at most `SCAN_PAIRS` (20,000) pairs; hitting
//! either bound with no 3D entity returns `false` (render engine's sheet), as do missing/unreadable
//! files, binary DXF and malformed group codes.

use std::fs::File;
use std::io::{BufRead, BufReader, Read};
use std::path::Path;

/// Byte cap of the front read; UNIT: bytes from file offset 0 (`File::take`), 256 KiB.
const SCAN_BYTES: u64 = 256 * 1024;

/// Pair cap of the scan loop; UNIT: group-code pairs parsed (20,000), second bound on huge sections.
const SCAN_PAIRS: usize = 20_000;

/// Group-70 bits that make a `POLYLINE` one f3d imports: 8 (3D polyline), 16 (3D mesh), 64
/// (polyface mesh). A 2D `POLYLINE` (flags without these bits) draws nothing in the viewer.
const POLYLINE_FLAGS_3D: u32 = 8 | 16 | 64;

/// Whether the DXF at `path` holds geometry f3d's Assimp importer draws (a `3DFACE`, or a
/// `POLYLINE` with a 3D/mesh/polyface group-70 flag).
///
/// CONTRACT: `false` for missing/unreadable/empty file, non-numeric first line (binary DXF
/// `AutoCAD Binary DXF` sentinel), malformed/non-UTF-8 line, no matching entity, or either bound
/// reached first — all route to the render engine.
pub(crate) fn is_3d(path: &Path) -> bool {
    let Ok(file) = File::open(path) else {
        return false;
    };
    let mut reader = BufReader::new(file.take(SCAN_BYTES));
    if strip_bom(&mut reader).is_none() {
        return false;
    }
    let mut line = Vec::new();

    // ORDER: group 0 starts entities/structural markers; only `ENTITIES` and `BLOCKS` (repeated
    // solids live in blocks) are scanned; `ENDSEC`/`EOF` clear the active-section flag.
    let mut in_a_scanned_section = false;
    // ORDER: section = code-2 value after `SECTION`; any code 0 resets `after_a_section`; only
    // `BLOCKS`/`ENTITIES` arm entity checks.
    let mut after_a_section = false;
    // ORDER: group-0 value `POLYLINE` arms `inside_a_polyline`; next code-70 pair decides and disarms.
    let mut inside_a_polyline = false;

    for _ in 0..SCAN_PAIRS {
        let Some(code) = next_code(&mut reader, &mut line) else {
            return false;
        };
        let Some(value) = next_value(&mut reader, &mut line) else {
            return false;
        };

        match code {
            0 => {
                in_a_scanned_section = in_a_scanned_section && value != "ENDSEC" && value != "EOF";
                after_a_section = value == "SECTION";
                inside_a_polyline = value == "POLYLINE";

                if in_a_scanned_section && value == "3DFACE" {
                    return true;
                }
            }
            2 if after_a_section => {
                after_a_section = false;
                in_a_scanned_section = value == "BLOCKS" || value == "ENTITIES";
            }
            70 if inside_a_polyline => {
                // ORDER: one 70 per polyline; disarm so a later entity's 70 is not read as this one's.
                inside_a_polyline = false;

                if value
                    .parse::<u32>()
                    .is_ok_and(|flags| flags & POLYLINE_FLAGS_3D != 0)
                {
                    return true;
                }
            }
            _ => {}
        }
    }

    false
}

/// Consume a leading UTF-8 BOM so the first line is a group code.
///
/// GOTCHA: `src/formats/model_formats.rs::ascii_dxf` accepts a BOM-prefixed front, but a BOM left
/// in place makes the first line parse as no code and a 3D drawing answer as a sheet. Only at the
/// window start (no later line can hold a BOM); `None` on `fill_buf` error.
fn strip_bom(reader: &mut impl BufRead) -> Option<()> {
    const BOM: &[u8] = b"\xEF\xBB\xBF";

    let head = reader.fill_buf().ok()?;
    if head.starts_with(BOM) {
        reader.consume(BOM.len());
    }

    Some(())
}

/// Next group code: trimmed line parsed as `i32`, or `None` at EOF/read error/non-UTF-8/non-numeric
/// line (the binary DXF sentinel opens with one).
fn next_code(reader: &mut impl BufRead, line: &mut Vec<u8>) -> Option<i32> {
    read_line(reader, line)?;

    std::str::from_utf8(line).ok()?.trim().parse().ok()
}

/// Next value line trimmed as UTF-8 (`None` at EOF/read error/non-UTF-8); may be empty and is never
/// parsed as a code.
fn next_value<'a>(reader: &mut impl BufRead, line: &'a mut Vec<u8>) -> Option<&'a str> {
    read_line(reader, line)?;

    std::str::from_utf8(line).ok().map(str::trim)
}

fn read_line(reader: &mut impl BufRead, line: &mut Vec<u8>) -> Option<()> {
    line.clear();

    let read = reader.read_until(b'\n', line).ok()?;

    (read > 0).then_some(())
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A drawing of one entity list after the header/tables sections a real file carries.
    fn drawing(entities: &str) -> String {
        format!(
            "0\nSECTION\n2\nHEADER\n9\n$ACADVER\n1\nAC1015\n0\nENDSEC\n\
             0\nSECTION\n2\nTABLES\n0\nENDSEC\n{entities}"
        )
    }

    fn section(name: &str, entities: &str) -> String {
        format!("0\nSECTION\n2\n{name}\n{entities}0\nENDSEC\n")
    }

    fn written(name: &str, body: &str) -> std::path::PathBuf {
        let folder = std::env::temp_dir().join("rust-hover-preview-dxf-scan");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let path = folder.join(name);
        std::fs::write(&path, body).expect("a drawing");

        path
    }

    fn is_3d_of(name: &str, body: &str) -> bool {
        is_3d(&written(name, body))
    }

    /// The two entities the viewer imports, in the section a drawing writes them in.
    #[test]
    fn a_face_and_a_3d_polyline_are_the_viewers_and_a_flat_one_is_not() {
        assert!(
            is_3d_of(
                "face.dxf",
                &drawing(&section("ENTITIES", "0\n3DFACE\n8\n0\n10\n0\n11\n1\n"))
            ),
            "a 3DFACE is the entity f3d's importer reads"
        );

        for (name, flags) in [("a 3d polyline", 8), ("a 3d mesh", 16), ("a polyface", 64)] {
            assert!(
                is_3d_of(
                    &format!("polyline-{flags}.dxf"),
                    &drawing(&section(
                        "ENTITIES",
                        &format!("0\nPOLYLINE\n8\n0\n66\n1\n70\n{flags}\n")
                    ))
                ),
                "`{name}` is a polyline the importer reads: 70 says so"
            );
        }

        // 2D POLYLINE (no 8/16/64 flag bit) is a sheet outline: f3d draws nothing and the model
        // claim must reject it.
        assert!(
            !is_3d_of(
                "flat.dxf",
                &drawing(&section("ENTITIES", "0\nPOLYLINE\n8\n0\n70\n1\n"))
            ),
            "a 2D POLYLINE is not geometry the viewer imports"
        );
    }

    /// CONTRACT: the scan reads group-code pairs, never raw text — a layer name or `TEXT` content
    /// spelled `3DFACE` is a 2D sheet; a byte search would misroute it to f3d.
    #[test]
    fn a_name_inside_a_value_is_not_an_entity() {
        assert!(
            !is_3d_of(
                "labelled.dxf",
                &drawing(&section(
                    "ENTITIES",
                    // The `1` (TEXT content) and `8` (layer name) group codes carry `3DFACE`
                    // strings; the `90`/`70` pairs are LWPOLYLINE vertex count and flags.
                    "0\nTEXT\n8\n3DFACE\n10\n0\n1\n3DFACE\n\
                     0\nLWPOLYLINE\n8\n3DFACE\n90\n2\n70\n0\n"
                ))
            ),
            "a `3DFACE` written as a value is a name a drawing carries"
        );
    }

    /// Geometry the viewer cannot draw: modern 2D entities and ACIS solids (a separate kernel's
    /// bodies, not meshes); each is a sheet the render engine imports whole.
    #[test]
    fn the_entities_the_viewer_has_no_reader_for_are_not_its() {
        assert!(
            !is_3d_of(
                "sheet.dxf",
                &drawing(&section(
                    "ENTITIES",
                    "0\nLWPOLYLINE\n90\n4\n70\n0\n\
                     0\nARC\n10\n0\n20\n0\n40\n5\n\
                     0\nCIRCLE\n10\n0\n20\n0\n40\n5\n\
                     0\nSPLINE\n70\n8\n\
                     0\nELLIPSE\n10\n0\n\
                     0\nHATCH\n2\n0\n\
                     0\nDIMENSION\n70\n32\n\
                     0\nMTEXT\n1\nnote\n\
                     0\n3DSOLID\n70\n1\n"
                ))
            ),
            "a drafting sheet of 2D entities and an ACIS body is the render engine's"
        );

        // `SPLINE` (70=8) and `BODY` (70=64) carry flags that would match `POLYLINE_FLAGS_3D` if the
        // 70 were read outside a POLYLINE; only a POLYLINE's flag word is inspected.
        assert!(
            !is_3d_of(
                "acis.dxf",
                &drawing(&section("ENTITIES", "0\nSPLINE\n70\n8\n0\nBODY\n70\n64\n"))
            ),
            "the flag word of an entity that is not a POLYLINE settles nothing"
        );
    }

    /// Both scanned sections matter: blocks are where repeated solids live, so a drawing whose only
    /// 3D geometry is an unplaced block is still f3d's.
    #[test]
    fn the_geometry_a_block_holds_is_the_viewers_too() {
        assert!(
            is_3d_of(
                "blocks.dxf",
                &drawing(&section(
                    "BLOCKS",
                    "0\nBLOCK\n2\nSOLID\n0\n3DFACE\n8\n0\n0\nENDBLK\n"
                ))
            ),
            "a block's own entities are geometry the viewer imports"
        );
    }

    /// Byte bound and binary spelling: a `3DFACE` past `SCAN_BYTES` is not seen -> false; binary DXF
    /// (`AutoCAD Binary DXF` sentinel where the first code would be) -> false.
    #[test]
    fn a_drawing_past_the_bound_and_one_written_as_binary_are_the_render_engines() {
        let mut late = drawing(&section("ENTITIES", "0\nLWPOLYLINE\n90\n4\n"));
        // Padding: 16,384 TEXT entities (32,768 pairs / 256 KiB) in their own ENTITIES section; both
        // SCAN_PAIRS (hit first at 20k) and SCAN_BYTES exclude the later 3DFACE while the file goes on.
        let padding = "0\nTEXT\n1\nfiller\n".repeat(SCAN_BYTES as usize / 16);
        late.push_str(&section("ENTITIES", &padding));
        late.push_str(&section("ENTITIES", "0\n3DFACE\n8\n0\n"));
        assert!(
            !is_3d_of("late.dxf", &late),
            "a drawing whose geometry is past the bound is the render engine's"
        );

        assert!(
            !is_3d_of(
                "binary.dxf",
                "AutoCAD Binary DXF\r\n\u{1a}\u{0}\u{0}0\u{0}S\u{0}E\u{0}C\u{0}T\u{0}"
            ),
            "the binary spelling is not one the viewer's importer reads"
        );
    }

    /// DXF writers right-justify group codes (`  0`); `next_code`/`next_value` trim each line, so
    /// indentation is irrelevant. The front matcher's pad acceptance is `src/formats/model_formats.rs::ascii_dxf`.
    #[test]
    fn a_code_written_in_the_columns_a_drawing_is_written_with_is_still_a_code() {
        assert!(
            is_3d_of(
                "padded.dxf",
                "  0\r\nSECTION\r\n  2\r\nENTITIES\r\n  0\r\n3DFACE\r\n  8\r\n0\r\n  0\r\nENDSEC\r\n"
            ),
            "a padded `3DFACE` is the entity the importer reads"
        );

        assert!(
            !is_3d_of(
                "padded-flat.dxf",
                "  0\r\nSECTION\r\n  2\r\nENTITIES\r\n  0\r\nPOLYLINE\r\n 70\r\n1\r\n"
            ),
            "and a padded 2D polyline is still the sheet's"
        );
    }

    /// UTF-8 BOM before the first code is stripped by `strip_bom` (mirroring
    /// `src/formats/model_formats.rs::ascii_dxf`); answer matches the BOM-less drawing.
    #[test]
    fn a_drawing_that_opens_with_a_bom_is_read_from_the_code_behind_it() {
        assert!(
            is_3d_of(
                "bom-face.dxf",
                "\u{feff}0\r\nSECTION\r\n2\r\nENTITIES\r\n0\r\n3DFACE\r\n8\r\n0\r\n0\r\nENDSEC\r\n"
            ),
            "the face behind a BOM is the entity the importer reads"
        );

        assert!(
            !is_3d_of(
                "bom-sheet.dxf",
                "\u{feff}0\r\nSECTION\r\n2\r\nENTITIES\r\n0\r\nLWPOLYLINE\r\n90\r\n2\r\n0\r\nENDSEC\r\n"
            ),
            "and a sheet behind one is still the render engine's"
        );
    }

    /// Missing file, empty file, and one truncated after `0`, `SECTION`, `2` (no section-name value)
    /// all answer false without error or retry.
    #[test]
    fn nothing_to_read_is_not_geometry() {
        assert!(!is_3d(Path::new("no-such-drawing.dxf")));
        assert!(!is_3d_of("empty.dxf", ""));
        assert!(!is_3d_of("truncated.dxf", "0\nSECTION\n2\n"));
    }
}
