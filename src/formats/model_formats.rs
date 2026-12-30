//! Model content claims: whether a file's head (and, for DXF, body) matches the format its
//! `[f3d]` name promises.
//!
//! Claim path: `src/formats/routing.rs::claim_models`/`claim_libre` call [`claims_content`]; false
//! yields no `Models` kind, so no f3d launch (`src/formats/f3d_render.rs`). Head bytes come from
//! `src/formats/head.rs::of`/`of_with_facts`; names absent from `MODEL_FORMATS` (user-added) are
//! trusted.
//!
//! Matchers: raw magic prefixes (`ZIP_MAGICS`, `hdf5`, `gzip`, TerraScan words, `las`, `bpf`,
//! `optech`, `quake_model`, `three_ds`, binary `fbx`/`gltf`, `usdc`, `openvdb`, `ply`, `nrrd`, binary
//! `stl`); container boxes accepted without inspection (`3mf`/`fcstd`/`slpk`/`usdz` zip;
//! `cdf`/`nc`/`ncdf`/`ex2`/`exo` CDF/HDF5; `abc` Ogawa/HDF5; `vtkhdf` HDF5/XML-VTK; `spz` gzip;
//! XML-or-zip `amf`/`ifc`; `usd` accepts usda/usdc/zip); `text_head` (prefix up to first control/invalid
//! byte, so binary payload behind a header still matches: legacy VTK, XML VTK, GML, BRep,
//! MetaImage, Radiance); `text_start` (whole-window `as_text` + BOM/whitespace trim: `solid`,
//! `#usda`, `#VRML`, `ISO-10303-21;`, `OFF` token, numeric PTS count); whole-window `as_text`
//! (`fbx` text `FBX`, `glTF` `"asset"`, COLLADA, AMF/IFC XML branches, IGES byte 72 `S`, any-text
//! PTX, OBJ statement tokens).
//!
//! GOTCHA: `.pic` maps to f3d's Radiance HDR reader (not Softimage PIC), so it checks `#?RADIANCE`.
//!
//! Four names have `None` matcher (front declares nothing checkable): `sbet`, `qi`, `splat`, `xbf`;
//! `claims_content` returns true before reading a head, leaving the verdict to f3d.
//!
//! Loose by design: user-added `[f3d]` names are trusted; unreadable fronts (cloud placeholder,
//! missing file) are trusted except DXF (`!is_a_dxf`); where f3d 4.0.1 is stricter (STEP
//! `FILE_SCHEMA`, GLB length, `.splat` PLY) this check is deliberately weaker so a preview is not
//! refused when f3d would open the file.
//!
//! Body check: `dxf` is the only name whose body is scanned
//! (`src/formats/model_formats/dxf.rs::is_3d`: group-code pairs for `3DFACE` or 3D/mesh/polyface
//! `POLYLINE`); f3d draws the 3D half and the render engine imports the 2D sheet, so routing asks
//! both readers (`src/formats/routing.rs::claim_libre`, `::claim_models`).

use crate::formats::head::{self, Facts};
use std::path::Path;

mod dxf;

/// Whether the file head (and DXF body) is the model the extension promises.
///
/// True when extension is missing/unknown in `MODEL_FORMATS`, when the row's matcher is `None`
/// (four frontless names), when the head is unreadable and the name is not `dxf`, or when the
/// matcher accepts. False when a known matcher rejects; DXF also requires
/// `src/formats/model_formats/dxf.rs::is_3d(path)`.
///
/// `facts` is the hover's already-read directory entry (`src/formats/head.rs::Facts`), used for
/// `src/formats/head.rs::of_with_facts` and full file length; `None` falls back to
/// `src/formats/head.rs::of(path)` and `fs::metadata(path).len()` (`0` if metadata fails).
pub(crate) fn claims_content(path: &Path, facts: Option<&Facts>) -> bool {
    let Some(extension) = extension_of(path) else {
        return true;
    };
    let Some((_, matches)) = MODEL_FORMATS.iter().find(|(name, _)| *name == extension) else {
        return true;
    };
    // Frontless rows return before any file is opened: no head can confirm or refuse them.
    let Some(matches) = matches else {
        return true;
    };

    let head = match facts {
        Some(facts) => head::of_with_facts(path, facts),
        None => head::of(path),
    };
    // Unreadable head (missing/cloud placeholder): trust the name (f3d answers), except DXF whose
    // body is the question and a nonexistent file has no geometry -> let the render engine claim it.
    let Some(head) = head else {
        return !is_a_dxf(path);
    };
    // Length comes from `Facts` when the caller has it, else one `fs::metadata`; only `stl` reads
    // its `len` argument (binary triangle count), all other matchers ignore it.
    let len = facts.map_or_else(
        || std::fs::metadata(path).map_or(0, |metadata| metadata.len()),
        Facts::len,
    );

    if !matches(head.bytes(), len) {
        return false;
    }

    // DXF front accepts only the ASCII SECTION opening; 3D-ness comes from a body scan
    // (`src/formats/model_formats/dxf.rs::is_3d`) because a matcher sees only the head window.
    extension != "dxf" || dxf::is_3d(path)
}

/// Whether `path`'s lowercased extension is `dxf` — the one model-list name a second kind can
/// draw (render engine imports the 2D sheet; f3d draws only 3D geometry; see
/// `src/formats/model_formats/dxf.rs::is_3d`). Used by `claims_content` for unreadable heads and
/// by `src/formats/routing.rs::claim_models` to require f3d installed.
pub(crate) fn is_a_dxf(path: &Path) -> bool {
    extension_of(path).is_some_and(|extension| extension == "dxf")
}

/// Lowercased final extension of `path` without its dot; `None` if absent or non-UTF-8.
fn extension_of(path: &Path) -> Option<String> {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(str::to_ascii_lowercase)
}

/// Whether `front` (head window bytes; may be a settled short front) and full file `len` bytes
/// match a format. `len` is `src/formats/head.rs::Facts::len()` or `fs::metadata` length (`0` if
/// missing); only `stl` reads it.
type Matcher = fn(&[u8], u64) -> bool;

/// What each model extension's head must say; `None` = frontless (trusted by name).
///
/// The table is the whole promise: a `[f3d]` name absent here is user-added and trusted. Multiple
/// names can share one matcher (`210`/`p21`/`step`/`stp`/`stpnc`, etc.). The test
/// `tests::the_table_says_a_matcher_for_every_name_the_list_carries_and_no_other` holds this table
/// and `src/formats/lists/built_ins.rs::DEFAULT_F3D_EXTENSIONS` to each other both ways (and no
/// duplicate rows).
const MODEL_FORMATS: &[(&str, Option<Matcher>)] = &[
    ("210", Some(step)),
    ("3ds", Some(three_ds)),
    ("3mf", Some(zip)),
    ("abc", Some(ogawa_or_hdf5)),
    ("amf", Some(amf_or_zip)),
    ("bin", Some(terrasolid)),
    ("bpf", Some(bpf)),
    ("brep", Some(brep)),
    ("cdf", Some(netcdf_or_hdf5)),
    ("csd", Some(optech)),
    ("dae", Some(collada)),
    // ASCII DXF front is `0\r\nSECTION`/`0\nSECTION` after optional BOM and <= `DXF_CODE_PAD`
    // padding; 3D-ness is decided from the body later (`dxf::is_3d`), not `is_a_dxf` (extension only).
    ("dxf", Some(ascii_dxf)),
    ("ex2", Some(netcdf_or_hdf5)),
    ("exo", Some(netcdf_or_hdf5)),
    ("fbx", Some(fbx)),
    ("fcstd", Some(zip)),
    ("glb", Some(gltf_binary)),
    ("gltf", Some(gltf_json)),
    ("gml", Some(gml)),
    ("ifc", Some(ifc)),
    ("iges", Some(iges)),
    ("igs", Some(iges)),
    ("las", Some(las)),
    ("laz", Some(las)),
    ("mdl", Some(quake_model)),
    ("mha", Some(meta_image)),
    ("mhd", Some(meta_image)),
    ("nc", Some(netcdf_or_hdf5)),
    ("ncdf", Some(netcdf_or_hdf5)),
    ("nhdr", Some(nrrd)),
    ("nrrd", Some(nrrd)),
    ("obj", Some(wavefront)),
    ("off", Some(object_file)),
    ("p21", Some(step)),
    ("pic", Some(radiance)),
    ("ply", Some(ply)),
    ("pts", Some(pts)),
    ("ptx", Some(ptx)),
    ("qi", None),
    ("sbet", None),
    ("slpk", Some(zip)),
    ("splat", None),
    ("spz", Some(gzip)),
    ("step", Some(step)),
    ("stl", Some(stl)),
    ("stp", Some(step)),
    ("stpnc", Some(step)),
    ("usd", Some(usd)),
    ("usda", Some(usda)),
    ("usdc", Some(usdc)),
    ("usdz", Some(zip)),
    ("vdb", Some(openvdb)),
    ("vrml", Some(vrml)),
    ("vti", Some(xml_vtk)),
    ("vtk", Some(vtk_legacy)),
    ("vtkhdf", Some(hdf5_or_xml_vtk)),
    ("vtm", Some(xml_vtk)),
    ("vtp", Some(xml_vtk)),
    ("vtr", Some(xml_vtk)),
    ("vts", Some(xml_vtk)),
    ("vtu", Some(xml_vtk)),
    ("wrl", Some(vrml)),
    ("xbf", None),
];

/// Whole `front` as valid text with no control chars except whitespace; a truncated trailing
/// UTF-8 sequence is accepted as its valid prefix (probe cut mid-character is still text).
fn as_text(front: &[u8]) -> Option<&str> {
    let text = match std::str::from_utf8(front) {
        Ok(text) => text,
        Err(error) if error.error_len().is_none() => {
            std::str::from_utf8(&front[..error.valid_up_to()]).ok()?
        }
        Err(_) => return None,
    };

    text.chars()
        .all(|character| character.is_whitespace() || !character.is_control())
        .then_some(text)
}

/// `as_text` result with all leading BOMs (`U+FEFF`) and whitespace trimmed; `None` if the whole
/// window is not text (binary payload behind a header disqualifies it; use `text_head`).
fn text_start(front: &[u8]) -> Option<&str> {
    let text = as_text(front)?;

    Some(text.trim_start_matches('\u{feff}').trim_start())
}

/// Leading text prefix of `front`: valid UTF-8 prefix up to first invalid byte, cut at first
/// control non-whitespace char, BOM/leading whitespace trimmed; empty -> `None`. Lets a text header
/// match when binary payload bytes follow it (unlike `as_text`/`text_start`).
fn text_head(front: &[u8]) -> Option<&str> {
    let text = match std::str::from_utf8(front) {
        Ok(text) => text,
        Err(error) => std::str::from_utf8(&front[..error.valid_up_to()]).ok()?,
    };
    let cut = text
        .find(|character: char| character.is_control() && !character.is_whitespace())
        .unwrap_or(text.len());

    let head = text[..cut].trim_start_matches('\u{feff}').trim_start();

    (!head.is_empty()).then_some(head)
}

/// Zip signatures: local file header `PK\x03\x04`, EOCD/empty archive `PK\x05\x06`, spanned
/// archive marker `PK\x07\x08`.
const ZIP_MAGICS: [&[u8]; 3] = [b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08"];

fn zip(front: &[u8], _len: u64) -> bool {
    ZIP_MAGICS.iter().any(|magic| front.starts_with(magic))
}

/// Max leading spaces/tabs stripped before the first DXF group code. Verbatim DXF right-justifies
/// group codes in three columns (opens `  0`); deeper indentation is rejected (see `ascii_dxf`).
const DXF_CODE_PAD: usize = 4;

/// ASCII DXF front: optional UTF-8 BOM, up to `DXF_CODE_PAD` spaces/tabs, then `0\r\nSECTION` or
/// `0\nSECTION`. Binary DXF sentinel `AutoCAD Binary DXF` is not accepted here (render engine's).
/// `src/formats/content_type/matchers.rs::is_dxf` delegates its ASCII branch here; its binary
/// branch is separate, so a front accepted here is a drawing on both roads.
pub(crate) fn ascii_dxf(front: &[u8], _len: u64) -> bool {
    let front = front.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(front);
    let pad = front
        .iter()
        .take(DXF_CODE_PAD)
        .take_while(|byte| **byte == b' ' || **byte == b'\t')
        .count();
    let front = &front[pad..];

    front.starts_with(b"0\r\nSECTION") || front.starts_with(b"0\nSECTION")
}

/// HDF5 8-byte magic `89 48 44 46 0d 0a 1a 0a`.
fn hdf5(front: &[u8], _len: u64) -> bool {
    front.starts_with(b"\x89HDF\r\n\x1a\n")
}

/// NetCDF classic/64-bit-offset magics `CDF\x01`/`CDF\x02`, or HDF5 (NetCDF-4).
fn netcdf_or_hdf5(front: &[u8], len: u64) -> bool {
    hdf5(front, len) || front.starts_with(b"CDF\x01") || front.starts_with(b"CDF\x02")
}

/// Alembic Ogawa prefix `Ogawa`, or HDF5.
fn ogawa_or_hdf5(front: &[u8], len: u64) -> bool {
    front.starts_with(b"Ogawa") || hdf5(front, len)
}

/// Gzip magic `1F 8B`; accepted for `spz` and as `vrml` fallback.
fn gzip(front: &[u8], _len: u64) -> bool {
    front.starts_with(&[0x1F, 0x8B])
}

/// PDAL TerraScan BIN header words (LE u32, needs >= 12 bytes): `HdrVersion`
/// (`TERRASOLID_Format_1`/`_2`) at offset 4 in {20010712, 20020715}, and `RecogVal` 970401 at
/// offset 8; `HdrSize` at 0 ignored because the reader does not check it.
fn terrasolid(front: &[u8], _len: u64) -> bool {
    const TERRASOLID_VERSIONS: [u32; 2] = [20_010_712, 20_020_715];
    if front.len() < 12 {
        return false;
    }
    let word =
        |at: usize| u32::from_le_bytes([front[at], front[at + 1], front[at + 2], front[at + 3]]);

    TERRASOLID_VERSIONS.contains(&word(4)) && word(8) == 970_401
}

/// LAS/LAZ magic `LASF` (LAZ keeps the same prefix).
fn las(front: &[u8], _len: u64) -> bool {
    front.starts_with(b"LASF")
}

/// BPF point-cloud magic `BPF!`.
fn bpf(front: &[u8], _len: u64) -> bool {
    front.starts_with(b"BPF!")
}

/// PDAL Optech cloud magic `CSD` (header follows).
fn optech(front: &[u8], _len: u64) -> bool {
    front.starts_with(b"CSD")
}

/// Quake/Half-Life magics: `IDPO`/`IDP2` alias models, `IDST` studio model.
const QUAKE_MAGICS: [&[u8]; 3] = [b"IDPO", b"IDP2", b"IDST"];

fn quake_model(front: &[u8], _len: u64) -> bool {
    QUAKE_MAGICS.iter().any(|magic| front.starts_with(magic))
}

/// 3D Studio first chunk id `0x4D4D` (only first two bytes `4D 4D` checked).
fn three_ds(front: &[u8], _len: u64) -> bool {
    front.starts_with(&[0x4D, 0x4D])
}

/// Binary FBX prefix `Kaydara FBX Binary`, or `as_text` full window contains `FBX` (not
/// restricted to a comment).
fn fbx(front: &[u8], _len: u64) -> bool {
    front.starts_with(b"Kaydara FBX Binary")
        || as_text(front).is_some_and(|text| text.contains("FBX"))
}

/// GLB magic `glTF` (version/length not checked here).
fn gltf_binary(front: &[u8], _len: u64) -> bool {
    front.starts_with(b"glTF")
}

/// `as_text` window contains `"asset"` substring (no JSON parse).
fn gltf_json(front: &[u8], _len: u64) -> bool {
    as_text(front).is_some_and(|text| text.contains("\"asset\""))
}

/// Binary ("crate") USD magic `PXR-USDC`.
fn usdc(front: &[u8], _len: u64) -> bool {
    front.starts_with(b"PXR-USDC")
}

/// Text USD starts `#usda` after BOM/whitespace (`text_start`).
fn usda(front: &[u8], _len: u64) -> bool {
    text_start(front).is_some_and(|text| text.starts_with("#usda"))
}

/// `.usd` accepts usda, usdc, or zip (`usdz` container).
fn usd(front: &[u8], len: u64) -> bool {
    usda(front, len) || usdc(front, len) || zip(front, len)
}

/// Text starts `#VRML` (`text_start`), or gzip magic (payload not verified).
fn vrml(front: &[u8], len: u64) -> bool {
    text_start(front).is_some_and(|text| text.starts_with("#VRML")) || gzip(front, len)
}

/// `# vtk DataFile` prefix in `text_head` (legacy VTK).
fn vtk_legacy(front: &[u8], _len: u64) -> bool {
    text_head(front).is_some_and(|text| text.starts_with("# vtk DataFile"))
}

/// `text_head` contains `<VTKFile` (XML VTK family; no XML parse).
fn xml_vtk(front: &[u8], _len: u64) -> bool {
    text_head(front).is_some_and(|text| text.contains("<VTKFile"))
}

/// `.vtkhdf`: HDF5 or XML VTK (`<VTKFile`).
fn hdf5_or_xml_vtk(front: &[u8], len: u64) -> bool {
    hdf5(front, len) || xml_vtk(front, len)
}

/// `NRRD` magic prefix (version digits not checked).
fn nrrd(front: &[u8], _len: u64) -> bool {
    front.starts_with(b"NRRD")
}

/// MetaImage: `text_head` contains `ObjectType` or `NDims` (either key; `key = value` header).
fn meta_image(front: &[u8], _len: u64) -> bool {
    text_head(front).is_some_and(|text| text.contains("ObjectType") || text.contains("NDims"))
}

/// OpenVDB magic `20 42 44 56 00 00 00 00` (space + `BDV` + four zero bytes).
fn openvdb(front: &[u8], _len: u64) -> bool {
    front.starts_with(&[0x20, b'B', b'D', b'V', 0, 0, 0, 0])
}

/// `as_text` window contains `<COLLADA` (full text window; no XML parse).
fn collada(front: &[u8], _len: u64) -> bool {
    as_text(front).is_some_and(|text| text.contains("<COLLADA"))
}

/// `text_head` contains `<gml` or `opengis.net/gml` (namespace fallback when `<gml:` sits past
/// the text-head prefix behind comments/attributes).
fn gml(front: &[u8], _len: u64) -> bool {
    text_head(front).is_some_and(|text| text.contains("<gml") || text.contains("opengis.net/gml"))
}

/// `as_text` window contains `<amf`, or zip magic (compressed AMF).
fn amf_or_zip(front: &[u8], len: u64) -> bool {
    as_text(front).is_some_and(|text| text.contains("<amf")) || zip(front, len)
}

/// `text_start` starts `ISO-10303-21;` (STEP exchange header).
fn step(front: &[u8], _len: u64) -> bool {
    text_start(front).is_some_and(|text| text.starts_with("ISO-10303-21;"))
}

/// `step`, or `as_text` contains `<ifc` (XML), or zip (IfcZIP).
fn ifc(front: &[u8], len: u64) -> bool {
    step(front, len) || as_text(front).is_some_and(|text| text.contains("<ifc")) || zip(front, len)
}

/// Fixed-column IGES: `as_text` whole window must pass, and 0-based byte 72 (column 73) is `S`.
fn iges(front: &[u8], _len: u64) -> bool {
    as_text(front).is_some() && front.get(72) == Some(&b'S')
}

/// `text_head` contains `DBRep_DrawableShape` or `CASCADE Topology`.
fn brep(front: &[u8], _len: u64) -> bool {
    text_head(front).is_some_and(|text| {
        text.contains("DBRep_DrawableShape") || text.contains("CASCADE Topology")
    })
}

/// `text_head` starts `#?RADIANCE` (f3d reads `.pic` as Radiance HDR, not Softimage PIC).
fn radiance(front: &[u8], _len: u64) -> bool {
    text_head(front).is_some_and(|text| text.starts_with("#?RADIANCE"))
}

/// `text_start` first whitespace token ends with `OFF` (OFF/COFF/NOFF/STOFF; arbitrary prefix accepted).
fn object_file(front: &[u8], _len: u64) -> bool {
    text_start(front).is_some_and(|text| {
        text.split_ascii_whitespace()
            .next()
            .is_some_and(|token| token.ends_with("OFF"))
    })
}

/// Wavefront OBJ statement tokens; `wavefront` requires whole-window `as_text` and matches any
/// line's first whitespace token after optional leading whitespace.
const OBJ_STATEMENTS: [&str; 10] = ["v", "vn", "vt", "f", "l", "p", "o", "g", "usemtl", "mtllib"];

fn wavefront(front: &[u8], _len: u64) -> bool {
    as_text(front).is_some_and(|text| {
        text.lines().any(|line| {
            line.split_ascii_whitespace()
                .next()
                .is_some_and(|word| OBJ_STATEMENTS.contains(&word))
        })
    })
}

/// `ply\n` or `ply\r\n` prefix (line ending matches the file).
fn ply(front: &[u8], _len: u64) -> bool {
    front.starts_with(b"ply\n") || front.starts_with(b"ply\r\n")
}

/// `text_start` first whitespace token parses as `u64` (point count); remaining points not checked.
fn pts(front: &[u8], _len: u64) -> bool {
    text_start(front).is_some_and(|text| {
        text.split_ascii_whitespace()
            .next()
            .is_some_and(|token| token.parse::<u64>().is_ok())
    })
}

/// Any whole window passing `as_text` (no magic/header check; PDAL holds PTX header to text only).
fn ptx(front: &[u8], _len: u64) -> bool {
    as_text(front).is_some()
}

/// ASCII STL starts `solid` (`text_start`), or binary STL needs `front.len() >= 84` and
/// `len >= 84 + 50 * triangle_count` (80-byte header, LE u32 count at offset 80, 50 bytes/triangle).
/// `len` is full file length, not `front.len()`; trailing bytes after the last triangle are allowed
/// (some pipelines leave them), while a count with no room in the file is rejected.
fn stl(front: &[u8], len: u64) -> bool {
    if text_start(front).is_some_and(|text| text.starts_with("solid")) {
        return true;
    }
    if front.len() < 84 {
        return false;
    }

    let triangles = u64::from(u32::from_le_bytes([
        front[80], front[81], front[82], front[83],
    ]));

    len >= 84 + 50 * triangles
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formats::lists::DEFAULT_F3D_EXTENSIONS;

    /// Built-in `[f3d]` list names (`DEFAULT_F3D_EXTENSIONS` split on `,`).
    fn names() -> Vec<&'static str> {
        DEFAULT_F3D_EXTENSIONS.split(',').collect()
    }

    /// Lookup `MODEL_FORMATS` row matcher; panics if row missing or matcher `None` (the four
    /// frontless names are tested through `claims_content` instead).
    fn matcher(name: &str) -> Matcher {
        MODEL_FORMATS
            .iter()
            .find(|(known, _)| *known == name)
            .expect("the model list's names all have a row")
            .1
            .expect("the name asked of declares a front of its own")
    }

    /// 4096-byte junk no model front accepts: 16 repetitions of 0x00..=0xFF (binary, starts no
    /// magic, LE u32 at offset 80 too large for the file length as an STL triangle count).
    fn junk() -> Vec<u8> {
        (0..4096).map(|index| (index % 256) as u8).collect()
    }

    /// Each listed format's real header is accepted by its matcher and `junk` is rejected;
    /// table/list completeness is checked by
    /// `the_table_says_a_matcher_for_every_name_the_list_carries_and_no_other`.
    #[test]
    fn every_family_of_model_is_claimed_by_its_own_head_and_nothing_else_is() {
        let heads: [(&str, &[u8]); 22] = [
            ("3mf", b"PK\x03\x04\x14\x00\x00\x00\x08\x00"),
            ("nc", b"\x89HDF\r\n\x1a\n\x00\x00\x00\x00"),
            ("cdf", b"CDF\x02\x00\x00\x00\x00"),
            ("exo", b"CDF\x01\x00\x00\x00\x00"),
            ("bin", b"8\x00\x00\x00\xeb\x7d\x31\x01\xa1\xce\x0e\x00"),
            ("las", b"LASF\x00\x00\x00\x00"),
            ("laz", b"LASF\x00\x00\x00\x00"),
            ("bpf", b"BPF!\x00\x00\x00\x00"),
            ("abc", b"Ogawa\x00\x00\x00"),
            ("csd", b"CSD\x00\x00\x00\x00\x00"),
            ("3ds", b"\x4d\x4d\x00\x00\x02\x00"),
            ("fbx", b"Kaydara FBX Binary  \x00\x1a\x00"),
            ("glb", b"glTF\x02\x00\x00\x00"),
            ("gltf", b"{\n  \"asset\": {\"version\": \"2.0\"}\n}\n"),
            ("usdc", b"PXR-USDC\x00\x00\x00\x00"),
            ("usda", b"#usda 1.0\n(\n)\n"),
            ("vdb", b"\x20BDV\x00\x00\x00\x00"),
            ("vrml", b"#VRML V2.0 utf8\nShape { }\n"),
            ("vtk", b"# vtk DataFile Version 3.0\nASCII\n"),
            (
                "vtu",
                b"<?xml version=\"1.0\"?>\n<VTKFile type=\"UnstructuredGrid\">\n",
            ),
            ("nrrd", b"NRRD0004\ntype: float\n"),
            ("mhd", b"ObjectType = Image\nNDims = 3\n"),
        ];

        for (name, head) in heads {
            assert!(
                matcher(name)(head, head.len() as u64),
                "`{name}` is the format its own head declares"
            );
            assert!(
                !matcher(name)(&junk(), 4096),
                "and junk of that name is not, so no viewer is started for it"
            );
        }

        // Text-front families (line/prefix based, not magic).
        for (name, head) in [
            ("stl", "solid cube\nendsolid cube\n"),
            ("ply", "ply\nformat ascii 1.0\n"),
            ("obj", "v 0 0 0\nf 1 2 3\n"),
            ("step", "ISO-10303-21;\nFILE_SCHEMA(('IFC4'));\n"),
            ("stp", "\u{feff}ISO-10303-21;\nHEADER;\n"),
            ("ifc", "ISO-10303-21;\nFILE_SCHEMA(('IFC4'));\n"),
            ("brep", "DBRep_DrawableShape\nCASCADE Topology V1\n"),
            ("off", "OFF\n3 1 0\n"),
            ("pts", "3\n0 0 0\n1 0 0\n0 1 0\n"),
            ("ptx", "1\n1\n1\n0\n0\n0\n0\n"),
            ("dae", "<?xml version=\"1.0\"?>\n<COLLADA xmlns=\"x\">\n"),
            ("gml", "<?xml version=\"1.0\"?>\n<gml:FeatureCollection>\n"),
            (
                "amf",
                "<?xml version=\"1.0\"?>\n<amf unit=\"millimeter\">\n",
            ),
            ("pic", "#?RADIANCE\nFORMAT=32-bit_rle_rgbe\n"),
        ] {
            assert!(
                matcher(name)(head.as_bytes(), head.len() as u64),
                "`{name}` is text of the shape its format declares"
            );
            assert!(
                !matcher(name)(&junk(), 4096),
                "and junk of that name is not"
            );
        }

        // IGES signature is a column (0-based byte 72 = `S`) rather than a string.
        let mut record = vec![b' '; 72];
        record.extend_from_slice(b"S      1\n");
        assert!(matcher("iges")(&record, record.len() as u64));
        assert!(matcher("igs")(&record, record.len() as u64));
        assert!(!matcher("iges")(&junk(), 4096));
    }

    /// `text_head` accepts a text header in front of a binary payload (arrays, curves, pixels):
    /// payload bytes after the prefix are not text but do not refuse the header; `as_text` alone
    /// would reject the window.
    #[test]
    fn a_text_header_over_a_binary_payload_is_still_the_format_it_names() {
        let heads: [(&str, &[u8]); 6] = [
            (
                "vtk",
                b"# vtk DataFile Version 4.2\nvtk output\nBINARY\n\x00\x01\x02\xff",
            ),
            (
                "vtp",
                b"<VTKFile type=\"PolyData\">\n<AppendedData>\x00\x01\xff",
            ),
            ("vtu", b"<VTKFile type=\"UnstructuredGrid\">\n\x01\x00\xff"),
            (
                "brep",
                b"\nOpen CASCADE Topology V4, (c) Open Cascade\n\x01\x00\xff",
            ),
            ("pic", b"#?RADIANCE\nFORMAT=32-bit_rle_rgbe\n\x02\x02\xff"),
            (
                "gml",
                b"<?xml version=\"1.0\"?>\n<CityModel xmlns:gml=\"http://www.opengis.net/gml\">\x01\xff",
            ),
        ];

        for (name, head) in heads {
            assert!(
                matcher(name)(head, head.len() as u64),
                "`{name}` is the header its format declares, whatever follows it"
            );
        }

        // `text_head` returns None on an empty prefix: PNG bytes under `vtk` have no header to match.
        assert!(
            !matcher("vtk")(b"\x89PNG\r\n\x1a\n\x00\x01", 8),
            "a file that opens with bytes that are not text has no header to read"
        );
    }

    /// Frontless names (`qi`/`sbet`/`splat`/`xbf`): `claims_content` returns true without reading
    /// a head, for text, junk, and nonexistent paths alike.
    #[test]
    fn the_names_whose_format_declares_nothing_are_claimed_by_their_name_alone() {
        let folder = std::env::temp_dir().join("rust-hover-preview-model-formats-frontless");
        std::fs::create_dir_all(&folder).expect("a test folder");

        for name in ["qi", "sbet", "splat", "xbf"] {
            let text = folder.join(format!("a-note.{name}"));
            std::fs::write(&text, b"just a note about the weather\n").expect("a text file");
            assert!(
                claims_content(&text, None),
                "`{name}` declares nothing in its front, so a text file of that name is claimed"
            );

            let binary = folder.join(format!("junk.{name}"));
            std::fs::write(&binary, junk()).expect("a binary file");
            assert!(
                claims_content(&binary, None),
                "and so is a binary file of that name"
            );

            // No head read: nonexistent path still answered true.
            assert!(
                claims_content(&folder.join(format!("no-such-cloud.{name}")), None),
                "a name that declares nothing is answered without reading anything"
            );
        }

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// Binary STL: count fits `len >= 84 + 50 * count`; trailing bytes after the last triangle
    /// allowed, a count with no room rejected.
    #[test]
    fn a_binary_mesh_is_a_count_that_fits_the_file() {
        let mut mesh = vec![0u8; 80];
        mesh.extend_from_slice(&7u32.to_le_bytes());
        mesh.extend_from_slice(&[0; 50 * 7]);

        assert!(
            matcher("stl")(&mesh, mesh.len() as u64),
            "eighty bytes, a count, and fifty bytes a triangle is the format"
        );

        let mut trailing = mesh.clone();
        trailing.extend_from_slice(&[0; 4]);
        assert!(
            matcher("stl")(&trailing, trailing.len() as u64),
            "trailing bytes after the last triangle are still the mesh"
        );

        let mut overshoot = mesh.clone();
        overshoot[80..84].copy_from_slice(&8u32.to_le_bytes());
        assert!(
            !matcher("stl")(&overshoot, overshoot.len() as u64),
            "a count the file has no room for is not a mesh"
        );
    }

    /// `.bin` is claimed only when PDAL TerraScan header words match (LE u32: `HdrVersion` at 4
    /// in {20010712, 20020715}, `RecogVal` 970401 at 8); junk, misplaced/zero words, and a PNG
    /// under `.bin` are rejected (`src/formats/content_type/probe.rs::of` classifies the picture
    /// separately).
    #[test]
    fn a_bin_is_a_model_only_where_pdal_finds_its_identifier() {
        let folder = std::env::temp_dir().join("rust-hover-preview-model-formats-bin");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let junk_file = folder.join("junk.bin");
        std::fs::write(&junk_file, junk()).expect("a junk file");
        assert!(
            !claims_content(&junk_file, None),
            "a `.bin` of junk is not a model, so the viewer is never started for it"
        );

        // Real header: HdrSize 56, version 20020715, identifier 970401.
        let mut head = b"8\x00\x00\x00\xeb\x7d\x31\x01\xa1\xce\x0e\x00".to_vec();
        head.extend_from_slice(&[0; 64]);
        let cloud = folder.join("cloud.bin");
        std::fs::write(&cloud, &head).expect("a cloud file");
        assert!(
            claims_content(&cloud, None),
            "the two words PDAL's reader checks are what a TerraScan BIN opens with"
        );

        // RecogVal at offset 0 (not 8) and zero at offset 4: rejected; matcher requires both
        // words at offsets 4 and 8.
        let mut misplaced = 970_401u32.to_le_bytes().to_vec();
        misplaced.extend_from_slice(&[0; 64]);
        assert!(
            !matcher("bin")(&misplaced, misplaced.len() as u64),
            "970401 at four bytes in is not the header PDAL parses"
        );

        let mut unidentified = 56u32.to_le_bytes().to_vec();
        unidentified.extend_from_slice(&20_020_715u32.to_le_bytes());
        unidentified.extend_from_slice(&[0; 64]);
        assert!(
            !matcher("bin")(&unidentified, unidentified.len() as u64),
            "a dated version with a recog value of zero is not a TerraScan header either"
        );

        let mut picture = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
        picture.extend_from_slice(&[0; 64]);
        assert!(
            !matcher("bin")(&picture, picture.len() as u64),
            "a picture named `.bin` is not a model: it is routed as the picture its head says"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// User-added `[f3d]` name -> trusted (`claims_content` true on junk); a valid mesh ->
    /// claimed; junk under `.stl` -> false.
    #[test]
    fn a_name_of_the_users_own_is_trusted_and_a_mesh_is_claimed_by_its_own_head() {
        let folder = std::env::temp_dir().join("rust-hover-preview-model-formats-names");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let added = folder.join("shape.xyz");
        std::fs::write(&added, junk()).expect("a file of a name of the user's own");
        assert!(
            claims_content(&added, None),
            "an extension this table has never seen is a name the user vouched for"
        );

        let mesh = folder.join("mesh.stl");
        std::fs::write(&mesh, b"solid cube\nendsolid cube\n").expect("an ascii mesh");
        assert!(
            claims_content(&mesh, None),
            "an ascii mesh is the format its name says"
        );

        let renamed = folder.join("renamed.stl");
        std::fs::write(&renamed, junk()).expect("a file that is not a mesh");
        assert!(
            !claims_content(&renamed, None),
            "and a file of that name which is neither solid nor a mesh whose count fits it is not"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// DXF asks body as well as front: `src/formats/model_formats/dxf.rs::is_3d` accepts
    /// `3DFACE`/3D `POLYLINE` entities;
    /// 2D sheets and unreadable/binary DXF are rejected (`src/formats/model_formats/dxf.rs::is_3d`).
    #[test]
    fn a_drawing_is_a_model_only_where_it_holds_geometry_the_viewer_reads() {
        let folder = std::env::temp_dir().join("rust-hover-preview-model-formats-dxf");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let sheet = folder.join("a-sheet.dxf");
        std::fs::write(
            &sheet,
            b"0\nSECTION\n2\nENTITIES\n0\nLWPOLYLINE\n90\n2\n0\nENDSEC\n0\nEOF\n",
        )
        .expect("a drawing");
        assert!(
            !claims_content(&sheet, None),
            "a sheet of 2D geometry is the render engine's, not a model"
        );

        let mesh = folder.join("a-mesh.dxf");
        std::fs::write(
            &mesh,
            b"0\nSECTION\n2\nENTITIES\n0\n3DFACE\n8\n0\n0\nENDSEC\n0\nEOF\n",
        )
        .expect("a drawing");
        assert!(
            claims_content(&mesh, None),
            "a drawing holding a face is the model the name promises"
        );

        // Verbatim DXF right-justifies codes in three columns (`  0\r\nSECTION`); padding is
        // formatting, the drawing behind it is the same.
        let padded_mesh = folder.join("a-padded-mesh.dxf");
        std::fs::write(
            &padded_mesh,
            b"  0\r\nSECTION\r\n  2\r\nENTITIES\r\n  0\r\n3DFACE\r\n  8\r\n0\r\n  0\r\nENDSEC\r\n  0\r\nEOF\r\n",
        )
        .expect("a drawing");
        assert!(
            claims_content(&padded_mesh, None),
            "a face written under a padded group code is the model it was unpadded"
        );

        let padded_sheet = folder.join("a-padded-sheet.dxf");
        std::fs::write(
            &padded_sheet,
            b"  0\r\nSECTION\r\n  2\r\nENTITIES\r\n  0\r\nLWPOLYLINE\r\n 90\r\n2\r\n  0\r\nENDSEC\r\n",
        )
        .expect("a drawing");
        assert!(
            !claims_content(&padded_sheet, None),
            "and a padded sheet is still the render engine's, as the unpadded one is"
        );

        // BOM is not a group code: `ascii_dxf` strips it, and `dxf::is_3d` also strips it before
        // scanning, so the drawing is answered as without it.
        let bom_mesh = folder.join("a-bom-mesh.dxf");
        std::fs::write(
            &bom_mesh,
            "\u{feff}0\r\nSECTION\r\n2\r\nENTITIES\r\n0\r\n3DFACE\r\n8\r\n0\r\n0\r\nENDSEC\r\n",
        )
        .expect("a drawing");
        assert!(
            claims_content(&bom_mesh, None),
            "a face behind a BOM is the model the drawing holds"
        );

        let bom_sheet = folder.join("a-bom-sheet.dxf");
        std::fs::write(
            &bom_sheet,
            "\u{feff}0\r\nSECTION\r\n2\r\nENTITIES\r\n0\r\nLWPOLYLINE\r\n90\r\n2\r\n0\r\nENDSEC\r\n",
        )
        .expect("a drawing");
        assert!(
            !claims_content(&bom_sheet, None),
            "and a sheet behind one is the render engine's too"
        );

        // Padding is bounded (`DXF_CODE_PAD` = 4): 8 spaces is not a valid group-code column.
        assert!(
            !matcher("dxf")(b"        0\r\nSECTION", 0),
            "a front indented past the columns a code is written in is no drawing"
        );

        // Binary DXF sentinel is recognized by `src/formats/content_type/matchers.rs::is_dxf` but
        // rejected by `ascii_dxf` (model claim), leaving it to the render engine
        // (`src/formats/routing.rs::claim_libre`).
        let binary = folder.join("a-binary.dxf");
        std::fs::write(
            &binary,
            b"AutoCAD Binary DXF\r\n\x1a\x00\x000\x00S\x00E\x00C\x00T",
        )
        .expect("a binary drawing");
        assert!(
            !claims_content(&binary, None),
            "a drawing written as binary is one the viewer cannot open"
        );

        // Non-DXF name: front answer alone, no body scan.
        let mesh_of_another_name = folder.join("mesh.stl");
        std::fs::write(&mesh_of_another_name, b"solid cube\nendsolid cube\n").expect("a mesh");
        assert!(claims_content(&mesh_of_another_name, None));

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// Table and built-in list match both ways (every name has a row, every row has a name) and
    /// no duplicate rows (`MODEL_FORMATS.len() == names.len()`).
    #[test]
    fn the_table_says_a_matcher_for_every_name_the_list_carries_and_no_other() {
        let names = names();

        for name in &names {
            assert!(
                MODEL_FORMATS.iter().any(|(known, _)| known == name),
                "`{name}` is a name the model list carries and this table says nothing about it"
            );
        }
        for (name, _) in MODEL_FORMATS {
            assert!(
                names.contains(name),
                "`{name}` is not a name the model list carries, so nothing claims it"
            );
        }
        assert_eq!(
            MODEL_FORMATS.len(),
            names.len(),
            "a name written down twice is a matcher one of the two never reaches"
        );
    }
}
