//! Legacy Word 97-2003 `.doc` to minimal WordprocessingML `.docx` for the configured engine.
//!
//! Reads the main text story (cut at a first-pages boundary) plus the first section's odd
//! header/footer stories through `super::ole::CompoundFile`; paragraph/character formatting
//! comes from formatted disk pages (`PAPX`/`CHPX`) and the style sheet, inline pictures from
//! the `Data` stream through `sprmCPicLocation` (0x6A03).
//! CONTRACT: structural failures (OLE/FIB/CLX/PAPX/CHPX/picture decode/package write) return
//! `None` (`false` from `to_minimal_docx`), leaving the original file to the engine; optional
//! style/font/section/header-footer metadata falls back to defaults and unsupported
//! characters/sprms are skipped rather than failing the document.

use super::ole::CompoundFile;
use super::opc::{escape_xml, package_budget};
use super::word::minimal;
use std::collections::HashMap;
use std::fs::File;
use std::io::Write;
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

// FibBase fields at `WordDocument` byte offsets 0/2/10. CONTRACT: wIdent must be 0xA5EC,
// nFib >= 0x00C0 (Word 97), fEncrypted clear; fWhichTblStm selects "1Table" else "0Table".
const WORD_IDENT: u16 = 0xA5EC;
const FIRST_WORD97_NFIB: u16 = 0x00C0;
const F_ENCRYPTED: u16 = 0x0100;
const F_WHICH_TBL_STM: u16 = 0x0200;

// Indices into FibRgFcLcb97 `(fc, lcb)` pairs: 1 Stshf (styles), 6 PlcfSed (sections),
// 12/13 PlcfBteChpx/Papx (FKP page tables), 15 SttbfFfn (fonts), 33 Clx (piece table);
// pair 11 (PlcfHdd) is passed inline in `to_minimal_docx_inner`.
const FIB_PAIR_STSHF: usize = 1;
const FIB_PAIR_PLCF_SED: usize = 6;
const FIB_PAIR_PLCF_BTE_CHPX: usize = 12;
const FIB_PAIR_PLCF_BTE_PAPX: usize = 13;
const FIB_PAIR_STTBF_FFN: usize = 15;
const FIB_PAIR_CLX: usize = 33;

// UNIT: FKP pages are 512-byte `WordDocument` blocks addressed by 22-bit BTE page numbers;
// MAX_TABLE_PART_BYTES caps each table-stream read, MAX_FKP_PAGES caps PLCF page entries.
const FKP_SIZE: usize = 512;
const MAX_FKP_PAGES: usize = 20_000;
const MAX_TABLE_PART_BYTES: usize = 64 * 1024 * 1024;

/// Height-estimate budget in pages for the cut; page boundaries (`page_break_before` and 0x0C)
/// are counted separately and cut at 3 in `DocBuilder::finish_paragraph`.
const PAGES_TO_KEEP: f32 = 3.0;
/// Hard caps for layout/input that cannot make progress: kept paragraphs and kept chars
/// (`feed_char` also caps pending at `MAX_KEPT_CHARS * 2`).
const MAX_PARAGRAPHS: usize = 5_000;
const MAX_KEPT_CHARS: usize = 100_000;

/// Convert a legacy `.doc` to a first-pages minimal `.docx` at `target`.
/// CONTRACT: returns false on unsupported/malformed input or package write failure; caller
/// `src/engines/office_condense/mod.rs::prepare_for_hover` then removes target and uses the
/// original source.
pub(crate) fn to_minimal_docx(source: &Path, target: &Path) -> bool {
    to_minimal_docx_inner(source, target).is_some()
}

fn to_minimal_docx_inner(source: &Path, target: &Path) -> Option<()> {
    // UNIT: FIB read is capped at 2048 bytes from WordDocument offset 0; the fixed 154-byte
    // guard covers FibBase (32) + csw/rgW97 (2+28) + cslw/rgLw97 (2+88) + cbRgFcLcb (2).
    let mut cfb = CompoundFile::open(source)?;
    let word_len = cfb.stream_len("WordDocument")?;
    let fib_len = word_len.min(2048) as usize;
    if fib_len < 154 {
        return None;
    }
    let fib = cfb.read_stream_range("WordDocument", 0, fib_len)?;
    let ident = u16_at(&fib, 0)?;
    let n_fib = u16_at(&fib, 2)?;
    let flags = u16_at(&fib, 10)?;
    if ident != WORD_IDENT || n_fib < FIRST_WORD97_NFIB || flags & F_ENCRYPTED != 0 {
        return None;
    }
    let table_name = if flags & F_WHICH_TBL_STM != 0 {
        "1Table"
    } else {
        "0Table"
    };
    let table_len = cfb.stream_len(table_name)?;

    let fib_shape = FibLayout::parse(&fib)?;
    let ccp_text = fib_shape.ccp_text;
    if ccp_text == 0 {
        return None;
    }
    let clx_pair = fib_shape.pair(&fib, FIB_PAIR_CLX)?;
    let pieces = parse_clx(&read_table_part(&mut cfb, table_name, table_len, clx_pair)?)?;
    if pieces.is_empty() {
        return None;
    }

    let styles = read_styles(
        &mut cfb,
        table_name,
        table_len,
        fib_shape.pair(&fib, FIB_PAIR_STSHF)?,
    )
    .unwrap_or_else(|| vec![Style::default()]);
    let fonts = read_font_names(
        &mut cfb,
        table_name,
        table_len,
        fib_shape.pair(&fib, FIB_PAIR_STTBF_FFN)?,
    )
    .unwrap_or_default();
    let section = read_section_props(
        &mut cfb,
        table_name,
        table_len,
        fib_shape.pair(&fib, FIB_PAIR_PLCF_SED)?,
    )
    .unwrap_or_default();
    // FIB pair 11 = PlcfHdd; header/footer CP base is ccpText + ccpFtn.
    let header_footer = read_header_footer(
        &mut cfb,
        table_name,
        table_len,
        fib_shape.pair(&fib, 11)?,
        &pieces,
        ccp_text.saturating_add(fib_shape.ccp_ftn),
    )
    .unwrap_or_default();
    let papx = read_papx_index(
        &mut cfb,
        table_name,
        table_len,
        fib_shape.pair(&fib, FIB_PAIR_PLCF_BTE_PAPX)?,
    )?;
    let chpx = read_chpx_index(
        &mut cfb,
        table_name,
        table_len,
        fib_shape.pair(&fib, FIB_PAIR_PLCF_BTE_CHPX)?,
    )?;

    // Style 0 (default paragraph style) gives document default font and half-point size.
    let default_char_props = resolve_paragraph_style(&styles, 0, &[]).1;
    let default_font = default_char_props.font.unwrap_or(0);
    let default_font_name = font_name(&fonts, default_font);

    let mut builder = DocBuilder {
        cfb: &mut cfb,
        styles: &styles,
        fonts: &fonts,
        papx: &papx,
        chpx: &chpx,
        section,
        paragraphs: Vec::new(),
        images: Vec::new(),
        pictures: HashMap::new(),
        media_budget: package_budget(),
        media_used: 0,
        field_stack: Vec::new(),
        pending: Vec::new(),
        page_boundaries: 0,
        estimated_height: 0.0,
        stop_pending: false,
        done: false,
        chars_kept: 0,
        failed: false,
    };

    read_main_story(&mut builder, &pieces, ccp_text)?;
    if builder.failed {
        return None;
    }
    if !builder.pending.is_empty() {
        let mark_fc = builder.pending.last().map(|(_, fc)| *fc).unwrap_or(0);
        builder.finish_paragraph(mark_fc)?;
    }
    if builder.failed || builder.paragraphs.is_empty() {
        return None;
    }

    let mut document = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" \
         xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" \
         xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" \
         xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" \
         xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><w:body>",
    );
    for paragraph in &builder.paragraphs {
        document.push_str(paragraph);
    }
    let has_header = header_footer.header.is_some();
    let has_footer = header_footer.footer.is_some();
    document.push_str(&section_xml(&builder.section, has_header, has_footer));
    document.push_str("</w:body></w:document>");

    let image_relationships: Vec<(String, String)> = builder
        .images
        .iter()
        .map(|image| (image.rel_id.clone(), image.target.clone()))
        .collect();
    let image_extensions: Vec<&str> = builder.images.iter().map(|image| image.extension).collect();
    let styles_xml =
        minimal::styles_document(&default_font_name, default_char_props.size.max(2) as u32);
    let relationships =
        minimal::document_relationships(&image_relationships, has_header, has_footer);

    let mut entries: Vec<(String, Vec<u8>)> = vec![
        (
            "[Content_Types].xml".to_owned(),
            minimal::content_types(&image_extensions, has_header, has_footer).into_bytes(),
        ),
        (
            "_rels/.rels".to_owned(),
            minimal::root_relationships().into_bytes(),
        ),
        ("word/document.xml".to_owned(), document.into_bytes()),
        ("word/styles.xml".to_owned(), styles_xml.into_bytes()),
        (
            "word/_rels/document.xml.rels".to_owned(),
            relationships.into_bytes(),
        ),
    ];
    if let Some(header) = header_footer.header {
        entries.push(("word/header1.xml".to_owned(), header.into_bytes()));
    }
    if let Some(footer) = header_footer.footer {
        entries.push(("word/footer1.xml".to_owned(), footer.into_bytes()));
    }
    for image in &builder.images {
        entries.push((
            format!("word/media/{}", image.filename),
            image.bytes.clone(),
        ));
    }
    write_minimal_package(target, &entries)
}

/// The FIB variable arrays' offsets into the read FIB bytes.
///
/// UNIT: byte offsets from `WordDocument` byte 0. After 32-byte FibBase: `csw` u16 at 32,
/// `rgW97` (csw*2 bytes), `cslw` u16, `rgLw97` (cslw*4 bytes), `cbRgFcLcb` u16, then `rgFcLcb97`
/// `(fc: u32, lcb: u32)` pairs. `cslw > 5` guarantees `rgLw97[3]` (`ccpText`) and `[4]` (`ccpFtn`).
struct FibLayout {
    rg_fc_lcb: usize,
    ccp_text: u32,
    ccp_ftn: u32,
}

impl FibLayout {
    fn parse(fib: &[u8]) -> Option<Self> {
        // csw/cslw/cbRgFcLcb are element counts; checked arithmetic rejects truncated arrays.
        let csw = u16_at(fib, 32)? as usize;
        let mut at = 34usize.checked_add(csw.checked_mul(2)?)?;
        let cslw = u16_at(fib, at)? as usize;
        let rg_lw = at.checked_add(2)?;
        at = rg_lw.checked_add(cslw.checked_mul(4)?)?;
        let cb_rg_fc_lcb = u16_at(fib, at)? as usize;
        let rg_fc_lcb = at.checked_add(2)?;
        if cslw <= 5 || cb_rg_fc_lcb == 0 {
            return None;
        }
        let ccp_text = u32_at(fib, rg_lw + 3 * 4)?;
        let ccp_ftn = u32_at(fib, rg_lw + 4 * 4)?;
        Some(Self {
            rg_fc_lcb,
            ccp_text,
            ccp_ftn,
        })
    }

    /// Read `(fc, lcb)` pair `index`; bounds-checks the read FIB slice, not `cbRgFcLcb`.
    fn pair(&self, fib: &[u8], index: usize) -> Option<(u32, u32)> {
        let at = self.rg_fc_lcb.checked_add(index.checked_mul(8)?)?;
        let fc = u32_at(fib, at)?;
        let lcb = u32_at(fib, at + 4)?;
        Some((fc, lcb))
    }
}

#[derive(Clone, Copy)]
struct Piece {
    cp_start: u32,
    cp_end: u32,
    fc: u32,
    compressed: bool,
}

/// Read `lcb` bytes at `fc` from the table stream; zero-length part is empty `Some`; rejects
/// allocations over `MAX_TABLE_PART_BYTES` and ranges past `table_len`.
fn read_table_part(
    cfb: &mut CompoundFile,
    table_name: &str,
    table_len: u64,
    pair: (u32, u32),
) -> Option<Vec<u8>> {
    let (fc, lcb) = pair;
    if lcb == 0 {
        return Some(Vec::new());
    }
    let lcb = lcb as usize;
    if lcb > MAX_TABLE_PART_BYTES {
        return None;
    }
    let end = u64::from(fc).checked_add(lcb as u64)?;
    if end > table_len {
        return None;
    }
    let bytes = cfb.read_stream_range(table_name, u64::from(fc), lcb)?;
    (bytes.len() == lcb).then_some(bytes)
}

/// Parse `Clx = Prc* Pcdt` into piece entries; Pcdt is tag 0x02 + u32 lcb + PlcPcd of `(n+1)`
/// u32 CPs + n 8-byte PCDs (`(len-4) % 12 == 0`, n capped at 100,000).
/// CONTRACT: malformed Prc/Pcdt/length returns None; returns an empty vec for `n == 0` (caller
/// rejects it); PCD bytes +2..+6 are fcCompressed: bit 30 fCompressed, low 30 bits raw fc; stored
/// `fc` is normalized to a `WordDocument` byte offset (raw fc / 2 when compressed, else raw fc).
fn parse_clx(clx: &[u8]) -> Option<Vec<Piece>> {
    let mut at = 0usize;
    while clx.get(at) == Some(&0x01) {
        let size = i16_at(clx, at + 1)?;
        if size < 0 {
            return None;
        }
        at = at.checked_add(3 + size as usize)?;
    }
    if clx.get(at) != Some(&0x02) {
        return None;
    }
    let lcb = u32_at(clx, at + 1)? as usize;
    let plc = clx.get(at + 5..at + 5 + lcb)?;
    if plc.len() < 4 || (plc.len() - 4) % 12 != 0 {
        return None;
    }
    let n = (plc.len() - 4) / 12;
    if n > 100_000 {
        return None;
    }
    let cp = |index: usize| u32_at(plc, index * 4);
    let mut pieces = Vec::with_capacity(n);
    for index in 0..n {
        let cp_start = cp(index)?;
        let cp_end = cp(index + 1)?;
        if cp_end < cp_start {
            return None;
        }
        // PCD is 8 bytes: flags u16, fcCompressed u32 at +2, prm u16.
        let pcd = 4 * (n + 1) + index * 8;
        let fc_compressed = u32_at(plc, pcd + 2)?;
        let compressed = fc_compressed & 0x4000_0000 != 0;
        let raw_fc = fc_compressed & 0x3FFF_FFFF;
        pieces.push(Piece {
            cp_start,
            cp_end,
            fc: if compressed { raw_fc / 2 } else { raw_fc },
            compressed,
        });
    }
    Some(pieces)
}

/// A paragraph property run: `[fc_start, fc_end)` with its style index and direct sprms.
/// UNIT: FC bounds are `WordDocument` byte offsets, not CPs; `grpprl` is raw sprm bytes.
struct PapxRun {
    fc_start: u32,
    fc_end: u32,
    istd: u16,
    grpprl: Vec<u8>,
}

/// A character property run; FC bounds are `WordDocument` byte offsets, empty grpprl = none.
struct ChpxRun {
    fc_start: u32,
    fc_end: u32,
    grpprl: Vec<u8>,
}

/// PAPX runs sorted by `fc_start`; `at(fc)` returns the preceding run only if it covers fc
/// (malformed overlapping runs can shadow earlier ones).
struct PapxIndex {
    runs: Vec<PapxRun>,
}

impl PapxIndex {
    fn at(&self, fc: u32) -> Option<&PapxRun> {
        let index = self.runs.partition_point(|run| run.fc_start <= fc);
        let run = self.runs.get(index.checked_sub(1)?)?;
        (run.fc_start <= fc && fc < run.fc_end).then_some(run)
    }
}

/// CHPX runs sorted by `fc_start`; `run_index_at(fc)` returns the preceding run's index and
/// grpprl when that run covers fc.
struct ChpxIndex {
    runs: Vec<ChpxRun>,
}

impl ChpxIndex {
    fn run_index_at(&self, fc: u32) -> Option<(usize, &[u8])> {
        let index = self.runs.partition_point(|run| run.fc_start <= fc);
        let candidate = index.checked_sub(1)?;
        let run = self.runs.get(candidate)?;
        (run.fc_start <= fc && fc < run.fc_end).then_some((candidate, run.grpprl.as_slice()))
    }
}

/// Read `PlcfBtePapx` (FIB pair 13): `(n+1)` u32 FCs + n u32 BTE page numbers (low 22 bits);
/// page number selects the 512-byte FKP at `pn * FKP_SIZE` in `WordDocument`.
/// FKP: last byte `crun`; `crun+1` u32 FCs; `crun` 13-byte BX entries whose first byte is the
/// PAPX word offset (*2); requires `4*(crun+1)+13*crun <= 511`. Bad/zero offsets, bad PAPX skipped.
/// CONTRACT: empty PLC gives empty index; malformed non-empty PLC length or n > MAX_FKP_PAGES
/// returns None; output sorted by `fc_start`.
fn read_papx_index(
    cfb: &mut CompoundFile,
    table_name: &str,
    table_len: u64,
    pair: (u32, u32),
) -> Option<PapxIndex> {
    let plc = read_table_part(cfb, table_name, table_len, pair)?;
    if plc.is_empty() {
        return Some(PapxIndex { runs: Vec::new() });
    }
    if plc.len() < 4 || (plc.len() - 4) % 8 != 0 {
        return None;
    }
    let n = (plc.len() - 4) / 8;
    if n > MAX_FKP_PAGES {
        return None;
    }
    let mut runs = Vec::new();
    for index in 0..n {
        let page_number = u32_at(&plc, 4 * (n + 1) + index * 4)? & 0x003F_FFFF;
        let page = cfb.read_stream_range(
            "WordDocument",
            u64::from(page_number) * FKP_SIZE as u64,
            FKP_SIZE,
        )?;
        if page.len() < FKP_SIZE {
            continue;
        }
        let crun = page[FKP_SIZE - 1] as usize;
        if 4 * (crun + 1) + 13 * crun > FKP_SIZE - 1 {
            continue;
        }
        for run_index in 0..crun {
            let fc_start = u32_at(&page, run_index * 4)?;
            let fc_end = u32_at(&page, run_index * 4 + 4)?;
            let offset = page[4 * (crun + 1) + run_index * 13] as usize * 2;
            if offset == 0 || offset >= FKP_SIZE {
                continue;
            }
            let Some((istd, grpprl)) = papx_in_fkp(&page, offset) else {
                continue;
            };
            runs.push(PapxRun {
                fc_start,
                fc_end,
                istd,
                grpprl: grpprl.to_vec(),
            });
        }
    }
    runs.sort_by_key(|run| run.fc_start);
    Some(PapxIndex { runs })
}

/// Decode one PAPX at word offset `at` (already *2) in an FKP page.
/// UNIT: body starts at `at+2` with length `2*next_byte` when `cb == 0`, else at `at+1` with
/// length `2*cb - 1`; body = u16 `istd` + grpprl. None on missing/short body or istd.
fn papx_in_fkp(page: &[u8], at: usize) -> Option<(u16, &[u8])> {
    let cb = *page.get(at)? as usize;
    let (start, len) = if cb == 0 {
        (at + 2, 2 * *page.get(at + 1)? as usize)
    } else {
        (at + 1, 2 * cb - 1)
    };
    let body = page.get(start..start + len)?;
    let istd = u16_at(body, 0)?;
    Some((istd, &body[2..]))
}

/// Read `PlcfBteChpx` (FIB pair 12): same PLC/FKP page addressing as `read_papx_index`; CHPX FKP
/// has `crun` 1-byte word offsets after `crun+1` FCs (`4*(crun+1)+crun <= 511`).
/// At `offset*2`: 1-byte `cb` + `cb` grpprl bytes; zero/OOB offset or truncated body records an
/// empty grpprl. CONTRACT: empty PLC gives empty index; malformed non-empty PLC length or
/// n > MAX_FKP_PAGES returns None; output sorted by `fc_start`.
fn read_chpx_index(
    cfb: &mut CompoundFile,
    table_name: &str,
    table_len: u64,
    pair: (u32, u32),
) -> Option<ChpxIndex> {
    let plc = read_table_part(cfb, table_name, table_len, pair)?;
    if plc.is_empty() {
        return Some(ChpxIndex { runs: Vec::new() });
    }
    if plc.len() < 4 || (plc.len() - 4) % 8 != 0 {
        return None;
    }
    let n = (plc.len() - 4) / 8;
    if n > MAX_FKP_PAGES {
        return None;
    }
    let mut runs = Vec::new();
    for index in 0..n {
        let page_number = u32_at(&plc, 4 * (n + 1) + index * 4)? & 0x003F_FFFF;
        let page = cfb.read_stream_range(
            "WordDocument",
            u64::from(page_number) * FKP_SIZE as u64,
            FKP_SIZE,
        )?;
        if page.len() < FKP_SIZE {
            continue;
        }
        let crun = page[FKP_SIZE - 1] as usize;
        if 4 * (crun + 1) + crun > FKP_SIZE - 1 {
            continue;
        }
        for run_index in 0..crun {
            let fc_start = u32_at(&page, run_index * 4)?;
            let fc_end = u32_at(&page, run_index * 4 + 4)?;
            let offset = page[4 * (crun + 1) + run_index] as usize * 2;
            let mut grpprl = Vec::new();
            if offset != 0 && offset < FKP_SIZE {
                let cb = page[offset] as usize;
                if let Some(bytes) = page.get(offset + 1..offset + 1 + cb) {
                    grpprl = bytes.to_vec();
                }
            }
            runs.push(ChpxRun {
                fc_start,
                fc_end,
                grpprl,
            });
        }
    }
    runs.sort_by_key(|run| run.fc_start);
    Some(ChpxIndex { runs })
}

/// One STD record from STSHF: `stk` style kind (1 paragraph, 2 character), `base` istd parent
/// (`0x0FFF` = no parent), and `papx`/`chpx` UPX grpprls. `Default` is the malformed-record
/// placeholder (`base == 0`).
#[derive(Clone, Default)]
struct Style {
    stk: u8,
    base: u16,
    papx: Vec<u8>,
    chpx: Vec<u8>,
}

/// Parse STSHF (FIB pair 1): u16 cbStshi; Stshi (`cstd` u16, `cbSTDBaseInFile` u16, ...);
/// `cstd` records each u16 cbStd + STD bytes.
/// STD: `cb_base` base bytes; bitfield2 at +2 (`stk` low nibble, `base` bits 4..16), bitfield3
/// at +4 (`cupx` low nibble); XstzName = u16 cch + cch UTF-16LE units + u16 NUL; then `cupx`
/// UPX records (u16 len + bytes). Paragraph (stk=1) UPX0 = 2-byte istd + PAPX, UPX1 = CHPX;
/// character (stk=2) UPX0 = CHPX; extra/unknown UPX ignored.
/// CONTRACT: None on truncated STSHF/STD bytes, cstd > 4096, or cb_base outside 10..=256; STD
/// shorter than cb_base or whose UPX start exceeds the record becomes `Style::default()`;
/// truncated UPX list stops that style.
fn read_styles(
    cfb: &mut CompoundFile,
    table_name: &str,
    table_len: u64,
    pair: (u32, u32),
) -> Option<Vec<Style>> {
    let data = read_table_part(cfb, table_name, table_len, pair)?;
    if data.len() < 6 {
        return None;
    }
    let cb_stshi = u16_at(&data, 0)? as usize;
    let cstd = u16_at(&data, 2)? as usize;
    let cb_base = u16_at(&data, 4)? as usize;
    if cstd > 4096 || !(10..=256).contains(&cb_base) {
        return None;
    }
    let mut at = 2usize.checked_add(cb_stshi)?;
    let mut styles = Vec::with_capacity(cstd);
    for _ in 0..cstd {
        let cb_std = u16_at(&data, at)? as usize;
        let std_bytes = data.get(at + 2..at + 2 + cb_std)?;
        at = at.checked_add(2 + cb_std)?;
        if std_bytes.len() < cb_base {
            styles.push(Style::default());
            continue;
        }
        let bitfield2 = u16_at(std_bytes, 2)?;
        let bitfield3 = u16_at(std_bytes, 4)?;
        let stk = (bitfield2 & 0x000F) as u8;
        let base = (bitfield2 >> 4) & 0x0FFF;
        let cupx = (bitfield3 & 0x000F) as usize;
        let cch = u16_at(std_bytes, cb_base)? as usize;
        let name_end = cb_base.checked_add(2)?.checked_add(cch.checked_mul(2)?)?;
        // XstzName = cch UTF-16 code units + u16 NUL; UPX records follow the NUL.
        let mut upx_at = name_end.checked_add(2)?;
        if upx_at > std_bytes.len() {
            styles.push(Style::default());
            continue;
        }
        let mut style = Style {
            stk,
            base,
            ..Style::default()
        };
        for upx_index in 0..cupx {
            let upx_len = u16_at(std_bytes, upx_at)? as usize;
            let upx_start = upx_at + 2;
            let upx_end = upx_start.checked_add(upx_len)?;
            let Some(upx) = std_bytes.get(upx_start..upx_end) else {
                break;
            };
            match (stk, upx_index) {
                (1, 0) => {
                    if upx.len() >= 2 {
                        style.papx = upx[2..].to_vec();
                    }
                }
                (1, 1) => style.chpx = upx.to_vec(),
                (2, 0) => style.chpx = upx.to_vec(),
                _ => {}
            }
            upx_at = upx_end;
        }
        styles.push(style);
    }
    Some(styles)
}

/// Read STTBF (FIB pair 15): u16 count at byte 0 (rejected if > 1024), entries start at byte 4;
/// each FFN is 1-byte cbFfn + cbFfn bytes, font name NUL-terminated UTF-16LE from FFN offset 39
/// (decoded lossily). Any truncated entry returns None (caller defaults to empty fonts).
fn read_font_names(
    cfb: &mut CompoundFile,
    table_name: &str,
    table_len: u64,
    pair: (u32, u32),
) -> Option<Vec<String>> {
    let data = read_table_part(cfb, table_name, table_len, pair)?;
    if data.len() < 4 {
        return None;
    }
    let count = u16_at(&data, 0)? as usize;
    if count > 1024 {
        return None;
    }
    let mut names = Vec::with_capacity(count);
    let mut at = 4usize;
    for _ in 0..count {
        let size = *data.get(at)? as usize;
        let ffn = data.get(at + 1..at + 1 + size)?;
        at += 1 + size;
        let raw = ffn.get(39..)?;
        let mut units = Vec::new();
        for pair in raw.as_chunks::<2>().0 {
            let unit = u16::from_le_bytes([pair[0], pair[1]]);
            if unit == 0 {
                break;
            }
            units.push(unit);
        }
        names.push(String::from_utf16_lossy(&units));
    }
    Some(names)
}

/// Font index lookup; missing or empty name falls back to "Times New Roman".
fn font_name(fonts: &[String], index: u16) -> String {
    fonts
        .get(index as usize)
        .filter(|name| !name.is_empty())
        .cloned()
        .unwrap_or_else(|| "Times New Roman".to_owned())
}

/// Section geometry in twips (1/1440 inch) from SEPX sprm operands.
/// Defaults: Letter 12240x15840 twips, 1440-twip (1 in) margins, gutter 0, footer distance
/// 720 twips (0.5 in); `content_height` floors usable text height at 720 twips.
#[derive(Clone)]
struct SectionProps {
    page_width: u32,
    page_height: u32,
    margin_left: u32,
    margin_right: u32,
    margin_top: u32,
    margin_bottom: u32,
    gutter: u32,
    footer_distance: u32,
}

impl Default for SectionProps {
    fn default() -> Self {
        Self {
            page_width: 12240,
            page_height: 15840,
            margin_left: 1440,
            margin_right: 1440,
            margin_top: 1440,
            margin_bottom: 1440,
            gutter: 0,
            footer_distance: 720,
        }
    }
}

impl SectionProps {
    fn content_height(&self) -> f32 {
        (self
            .page_height
            .saturating_sub(self.margin_top)
            .saturating_sub(self.margin_bottom)
            .max(720)) as f32
    }
}

/// Read first section from PLCF of SED (FIB pair 6): `(n+1)` u32 CPs then n 12-byte SEDs;
/// first SED starts at `4*(n+1)` with i32 `fcSepx` at +2. At `fcSepx`: u16 cb + cb-byte
/// grpprl; operands are twips (see `SectionProps` defaults).
/// CONTRACT: table-read failure returns None; missing/short PLC, negative fcSepx, cb 0 or >4096,
/// or zero page width/height falls back to `SectionProps::default()`.
fn read_section_props(
    cfb: &mut CompoundFile,
    table_name: &str,
    table_len: u64,
    pair: (u32, u32),
) -> Option<SectionProps> {
    let plc = read_table_part(cfb, table_name, table_len, pair)?;
    let mut props = SectionProps::default();
    if plc.len() < 20 {
        return Some(props);
    }
    let n = (plc.len() - 4) / 16;
    if n == 0 {
        return Some(props);
    }
    let sed_at = 4 * (n + 1);
    let fc_sepx = i32_at(&plc, sed_at + 2)?;
    if fc_sepx < 0 {
        return Some(props);
    }
    let fc_sepx = fc_sepx as u64;
    let header = cfb.read_stream_range("WordDocument", fc_sepx, 2)?;
    if header.len() < 2 {
        return Some(props);
    }
    let cb = u16_at(&header, 0)? as usize;
    if cb == 0 || cb > 4096 {
        return Some(props);
    }
    let grpprl = cfb.read_stream_range("WordDocument", fc_sepx + 2, cb)?;
    if grpprl.len() < cb {
        return Some(props);
    }
    for_each_sprm(&grpprl, |sprm, operand| match sprm {
        0xB01F if operand.len() >= 2 => {
            props.page_width = u16::from_le_bytes([operand[0], operand[1]]) as u32
        }
        0xB020 if operand.len() >= 2 => {
            props.page_height = u16::from_le_bytes([operand[0], operand[1]]) as u32
        }
        0xB021 if operand.len() >= 2 => {
            props.margin_left = u16::from_le_bytes([operand[0], operand[1]]) as u32
        }
        0xB022 if operand.len() >= 2 => {
            props.margin_right = u16::from_le_bytes([operand[0], operand[1]]) as u32
        }
        0x9023 if operand.len() >= 2 => {
            props.margin_top = u16::from_le_bytes([operand[0], operand[1]]) as u32
        }
        0x9024 if operand.len() >= 2 => {
            props.margin_bottom = u16::from_le_bytes([operand[0], operand[1]]) as u32
        }
        0xB025 if operand.len() >= 2 => {
            props.gutter = u16::from_le_bytes([operand[0], operand[1]]) as u32
        }
        0xB018 if operand.len() >= 2 => {
            let distance = u16::from_le_bytes([operand[0], operand[1]]) as u32;
            if distance > 0 {
                props.footer_distance = distance;
            }
        }
        _ => {}
    });
    if props.page_width == 0 || props.page_height == 0 {
        return Some(SectionProps::default());
    }
    Some(props)
}

fn section_xml(section: &SectionProps, has_header: bool, has_footer: bool) -> String {
    let mut xml = String::from("<w:sectPr>");
    if has_header {
        xml.push_str("<w:headerReference w:type=\"default\" r:id=\"rIdHeader\"/>");
    }
    if has_footer {
        xml.push_str("<w:footerReference w:type=\"default\" r:id=\"rIdFooter\"/>");
    }
    xml.push_str(&format!(
        "<w:pgSz w:w=\"{}\" w:h=\"{}\"/><w:pgMar w:top=\"{}\" w:right=\"{}\" w:bottom=\"{}\" w:left=\"{}\" w:header=\"720\" w:footer=\"{}\" w:gutter=\"{}\"/></w:sectPr>",
        section.page_width,
        section.page_height,
        section.margin_top,
        section.margin_right,
        section.margin_bottom,
        section.margin_left,
        section.footer_distance,
        section.gutter
    ));
    xml
}

/// Walk one `grpprl`, passing each sprm and its operand. Operand length comes from `spra`
/// (bits 13..=15): 0/1 -> 1 byte, 2/4/5 -> 2, 3 -> 4, 7 -> 3. `spra == 6` operands are variable:
/// usually a 1-byte `cb` followed by `cb` bytes; `sprmTDefTable` (0xD608) instead has a 2-byte
/// `cb` and yields `cb.saturating_sub(1)` operand bytes.
/// CONTRACT: stops silently at the first truncated sprm/length/operand; earlier visited sprms stay
/// applied.
fn for_each_sprm(grpprl: &[u8], mut visit: impl FnMut(u16, &[u8])) {
    let mut at = 0usize;
    while at + 2 <= grpprl.len() {
        let sprm = u16::from_le_bytes([grpprl[at], grpprl[at + 1]]);
        at += 2;
        let spra = (sprm >> 13) & 0x7;
        let (operand_at, len) = match spra {
            0 | 1 => (at, 1),
            2 | 4 | 5 => (at, 2),
            3 => (at, 4),
            7 => (at, 3),
            _ if sprm == 0xD608 => {
                let Some(cb) = grpprl
                    .get(at..at + 2)
                    .map(|bytes| u16::from_le_bytes([bytes[0], bytes[1]]) as usize)
                else {
                    return;
                };
                (at + 2, cb.saturating_sub(1))
            }
            _ => {
                let Some(&cb) = grpprl.get(at) else {
                    return;
                };
                (at + 1, cb as usize)
            }
        };
        let Some(operand) = grpprl.get(operand_at..operand_at + len) else {
            return;
        };
        visit(sprm, operand);
        at = operand_at + len;
    }
}

/// Paragraph properties resolved from PAPX sprms.
/// UNIT: indents/spacing in twips; `first_line < 0` becomes `w:hanging`; `line_spacing` from
/// sprmPDyaLine 0x6412 is `(dya, mult)`: when dya > 0, mult != 0 means auto multiple
/// (`base_line * dya / 240` for estimation; `w:lineRule="auto"` with dya in XML), mult == 0
/// means exact twips (`w:lineRule="exact"`). `jc`: 1 center, 2 right, 3..=5 both, 6 distribute.
/// `in_table` (0x2416) and `row_end`/sprmPFTtp (0x2417) gate the mid-table cut.
#[derive(Clone, Default)]
struct ParagraphProps {
    jc: u8,
    keep_lines: bool,
    keep_next: bool,
    page_break_before: bool,
    indent_left: i32,
    indent_right: i32,
    first_line: i32,
    before: u16,
    after: u16,
    line_spacing: Option<(i16, i16)>,
    in_table: bool,
    row_end: bool,
}

/// Character properties resolved from CHPX/style sprms.
/// UNIT: `size` half-points (default 24 = 12 pt; `w:sz` value); `color` is 0x00BBGGRR from
/// sprmCCv 0x6870 (low byte red, emitted RRGGBB); `picture` is a byte offset into `Data`
/// (sprmCPicLocation 0x6A03); `vert_align` 1 superscript / 2 subscript / 0 baseline.
#[derive(Clone)]
struct CharProps {
    font: Option<u16>,
    size: u16,
    bold: bool,
    italic: bool,
    strike: bool,
    small_caps: bool,
    caps: bool,
    underline: bool,
    hidden: bool,
    vert_align: u8,
    color: Option<u32>,
    picture: Option<u32>,
    char_style: Option<u16>,
}

impl Default for CharProps {
    fn default() -> Self {
        Self {
            font: None,
            size: 24,
            bold: false,
            italic: false,
            strike: false,
            small_caps: false,
            caps: false,
            underline: false,
            hidden: false,
            vert_align: 0,
            color: None,
            picture: None,
            char_style: None,
        }
    }
}

/// CONTRACT: toggle operand 0 clears, 1 sets, 0x81 flips; empty/other leaves unchanged.
fn apply_toggle(current: &mut bool, operand: &[u8]) {
    match operand.first() {
        Some(0) => *current = false,
        Some(1) => *current = true,
        Some(0x81) => *current = !*current,
        _ => {}
    }
}

/// Apply paragraph sprms in order; unknown/malformed sprms ignored by `for_each_sprm`.
fn apply_paragraph_sprms(props: &mut ParagraphProps, grpprl: &[u8]) {
    for_each_sprm(grpprl, |sprm, operand| match sprm {
        0x2403 | 0x2461 if !operand.is_empty() => props.jc = operand[0],
        0x2405 if !operand.is_empty() => props.keep_lines = operand[0] != 0,
        0x2406 if !operand.is_empty() => props.keep_next = operand[0] != 0,
        0x2407 if !operand.is_empty() => props.page_break_before = operand[0] != 0,
        0x840E | 0x845D if operand.len() >= 2 => {
            props.indent_right = i16::from_le_bytes([operand[0], operand[1]]) as i32;
        }
        0x840F | 0x845E if operand.len() >= 2 => {
            props.indent_left = i16::from_le_bytes([operand[0], operand[1]]) as i32;
        }
        0x8411 | 0x8460 if operand.len() >= 2 => {
            props.first_line = i16::from_le_bytes([operand[0], operand[1]]) as i32;
        }
        0xA413 if operand.len() >= 2 => {
            props.before = u16::from_le_bytes([operand[0], operand[1]]);
        }
        0xA414 if operand.len() >= 2 => {
            props.after = u16::from_le_bytes([operand[0], operand[1]]);
        }
        0x6412 if operand.len() >= 4 => {
            props.line_spacing = Some((
                i16::from_le_bytes([operand[0], operand[1]]),
                i16::from_le_bytes([operand[2], operand[3]]),
            ));
        }
        0x2416 if !operand.is_empty() => props.in_table = operand[0] != 0,
        0x2417 if !operand.is_empty() => props.row_end = operand[0] != 0,
        _ => {}
    });
    if props.in_table && !props.row_end {
        // No-op: `DocBuilder::finish_paragraph` cuts only when `!in_table || row_end`, so an
        // in-table cell paragraph never ends extraction before its row-end (sprmPFTtp) mark.
    }
}

/// Apply character sprms in order; toggles via `apply_toggle`, size clamped >= 2 half-points,
/// 0x6A03 records the `Data` offset, 0x4A30 records the character style index.
fn apply_char_sprms(props: &mut CharProps, grpprl: &[u8]) {
    for_each_sprm(grpprl, |sprm, operand| match sprm {
        0x0835 => apply_toggle(&mut props.bold, operand),
        0x0836 => apply_toggle(&mut props.italic, operand),
        0x0837 | 0x2A53 => apply_toggle(&mut props.strike, operand),
        0x083A => apply_toggle(&mut props.small_caps, operand),
        0x083B => apply_toggle(&mut props.caps, operand),
        0x083C => apply_toggle(&mut props.hidden, operand),
        0x2A3E if !operand.is_empty() => props.underline = operand[0] != 0,
        0x2A48 if !operand.is_empty() => {
            props.vert_align = match operand[0] {
                1 => 1,
                2 => 2,
                _ => 0,
            };
        }
        0x4A43 if operand.len() >= 2 => {
            props.size = u16::from_le_bytes([operand[0], operand[1]]).max(2);
        }
        0x4A4F | 0x4A51 if operand.len() >= 2 => {
            props.font = Some(u16::from_le_bytes([operand[0], operand[1]]));
        }
        0x4A30 if operand.len() >= 2 => {
            props.char_style = Some(u16::from_le_bytes([operand[0], operand[1]]));
        }
        0x6870 if operand.len() >= 4 => {
            props.color = Some(u32::from_le_bytes([
                operand[0], operand[1], operand[2], operand[3],
            ]));
        }
        0x6A03 if operand.len() >= 4 => {
            props.picture = Some(u32::from_le_bytes([
                operand[0], operand[1], operand[2], operand[3],
            ]));
        }
        _ => {}
    });
}

/// Style indices from root to `istd` following `base` links; stops on out-of-range/cycle,
/// `0x0FFF` no-parent sentinel, or 32-link cap; returned chain is ordered root -> leaf.
fn style_chain(styles: &[Style], istd: u16) -> Vec<usize> {
    let mut chain = Vec::new();
    let mut current = Some(istd);
    let mut seen = 0usize;
    while let Some(index) = current {
        let index = index as usize;
        if index >= styles.len() || chain.contains(&index) || seen >= 32 {
            break;
        }
        chain.push(index);
        seen += 1;
        let base = styles[index].base;
        current = (base != 0x0FFF).then_some(base);
    }
    chain.reverse();
    chain
}

/// Resolve `(paragraph, char_base)`: style 0 defaults (if paragraph style and not already in
/// chain), then style chain root -> leaf, then direct PAPX sprms last so direct overrides.
fn resolve_paragraph_style(
    styles: &[Style],
    istd: u16,
    direct: &[u8],
) -> (ParagraphProps, CharProps) {
    let mut paragraph = ParagraphProps::default();
    let mut character = CharProps::default();
    let chain = style_chain(styles, istd);
    if !chain.contains(&0) && styles.first().is_some_and(|style| style.stk == 1) {
        apply_paragraph_sprms(&mut paragraph, &styles[0].papx);
        apply_char_sprms(&mut character, &styles[0].chpx);
    }
    for index in chain {
        apply_paragraph_sprms(&mut paragraph, &styles[index].papx);
        apply_char_sprms(&mut character, &styles[index].chpx);
    }
    apply_paragraph_sprms(&mut paragraph, direct);
    (paragraph, character)
}

/// Resolve char props from paragraph base: last direct sprmCIstd (0x4A30) selects a character
/// style chain applied first, then direct sprms are applied last so direct overrides style.
fn resolve_char_props(styles: &[Style], paragraph_base: &CharProps, direct: &[u8]) -> CharProps {
    let mut props = paragraph_base.clone();
    let mut char_style = None;
    for_each_sprm(direct, |sprm, operand| {
        if sprm == 0x4A30 && operand.len() >= 2 {
            char_style = Some(u16::from_le_bytes([operand[0], operand[1]]));
        }
    });
    if let Some(style_index) = char_style {
        for index in style_chain(styles, style_index) {
            apply_char_sprms(&mut props, &styles[index].chpx);
        }
    }
    apply_char_sprms(&mut props, direct);
    props
}

/// One embedded image in the minimal package; numbering is 1-based (`rIdImg{n}`,
/// `image{n}.{ext}`, target `media/image{n}.{ext}`), matching `minimal::document_relationships`.
/// Every emitted 0x01 anchor owns one entry (repeat Data offsets are not deduplicated), so its
/// full byte copy is charged against `media_budget` in `picture_at`.
struct EmbeddedImage {
    rel_id: String,
    target: String,
    filename: String,
    extension: &'static str,
    bytes: Vec<u8>,
}

/// State assembling paragraphs, pictures, fields and the first-pages cut while reading the story.
///
/// INVARIANT: `field_stack` spans paragraph marks (fields can wrap paragraphs); each entry is
/// false until its 0x14 separator, and any false entry suppresses text as field instruction.
/// `pending` holds `(char, WordDocument byte FC)` for the open paragraph; `pictures` caches Data
/// offset -> decoded picture or None (parse failure) so repeat anchors skip decoding, while
/// `media_budget` is charged per emitted copy in `picture_at`, not per unique offset.
struct DocBuilder<'a> {
    cfb: &'a mut CompoundFile,
    styles: &'a [Style],
    fonts: &'a [String],
    papx: &'a PapxIndex,
    chpx: &'a ChpxIndex,
    section: SectionProps,
    paragraphs: Vec<String>,
    images: Vec<EmbeddedImage>,
    pictures: HashMap<u32, Option<PictureBytes>>,
    media_budget: u64,
    media_used: u64,
    field_stack: Vec<bool>,
    pending: Vec<(char, u32)>,
    page_boundaries: usize,
    estimated_height: f32,
    stop_pending: bool,
    done: bool,
    chars_kept: usize,
    failed: bool,
}

impl DocBuilder<'_> {
    fn finish_paragraph(&mut self, mark_fc: u32) -> Option<()> {
        // GOTCHA: paragraph style/props and mark formatting are keyed by the paragraph mark's
        // WordDocument byte FC (`mark_fc`), not by CP; missing PAPX falls back to style 0.
        let (paragraph_props, paragraph_char_base) = match self.papx.at(mark_fc) {
            Some(run) => resolve_paragraph_style(self.styles, run.istd, &run.grpprl),
            None => resolve_paragraph_style(self.styles, 0, &[]),
        };

        let mark_direct = self
            .chpx
            .run_index_at(mark_fc)
            .map(|(_, grpprl)| grpprl)
            .unwrap_or(&[]);
        let mark_props = resolve_char_props(self.styles, &paragraph_char_base, mark_direct);

        let mut runs_xml = String::new();
        let mut text_chars = 0usize;
        let mut max_size = paragraph_char_base.size.max(mark_props.size);
        let mut explicit_page_breaks = 0usize;

        if paragraph_props.page_break_before {
            self.page_boundaries += 1;
        }

        let chars = std::mem::take(&mut self.pending);
        let mut current_run: Option<(Option<usize>, CharProps, String)> = None;
        let mut pending_text = String::new();

        for (ch, fc) in chars {
            // Fields: 0x13 begin pushes false (instruction), 0x14 separator sets last true
            // (result visible), 0x15 end pops; any open field still false suppresses chars.
            // INVARIANT: `field_stack` persists across paragraph marks, not reset per paragraph.
            match ch {
                '\u{13}' => {
                    self.field_stack.push(false);
                    continue;
                }
                '\u{14}' => {
                    if let Some(seen) = self.field_stack.last_mut() {
                        *seen = true;
                    }
                    continue;
                }
                '\u{15}' => {
                    self.field_stack.pop();
                    continue;
                }
                _ => {
                    if self.field_stack.iter().any(|seen| !seen) {
                        continue;
                    }
                }
            }
            // 0x01 = inline picture anchor; resolved sprmCPicLocation (0x6A03) gives the Data
            // offset. No sprm -> skipped; unresolved offset sets `failed` and aborts conversion.
            // Every anchor emits a fresh media part, and `picture_at` charges its bytes even on
            // a cached Data offset, so N repeats cost N copies of the budget.
            if ch == '\u{01}' {
                flush_current_run(
                    &mut runs_xml,
                    &mut current_run,
                    &mut pending_text,
                    self.fonts,
                );
                let direct = self
                    .chpx
                    .run_index_at(fc)
                    .map(|(_, grpprl)| grpprl)
                    .unwrap_or(&[]);
                let props = resolve_char_props(self.styles, &paragraph_char_base, direct);
                if let Some(offset) = props.picture {
                    let Some(picture) = self.picture_at(offset) else {
                        self.failed = true;
                        return None;
                    };
                    let extension = picture.extension;
                    let (cx, cy) = (picture.cx, picture.cy);
                    let index = self.images.len() + 1;
                    let rel_id = format!("rIdImg{index}");
                    let filename = format!("image{index}.{extension}");
                    let target = format!("media/{filename}");
                    let name = format!("Picture {index}");
                    let drawing = format!(
                        "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">\
                         <wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>\
                         <wp:docPr id=\"{index}\" name=\"{name}\"/><wp:cNvGraphicFramePr/>\
                         <a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">\
                         <pic:pic><pic:nvPicPr><pic:cNvPr id=\"{index}\" name=\"{filename}\"/><pic:cNvPicPr/></pic:nvPicPr>\
                         <pic:blipFill><a:blip r:embed=\"{rel_id}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>\
                         <pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm>\
                         <a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>\
                         </a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
                    );
                    runs_xml.push_str(&drawing);
                    self.images.push(EmbeddedImage {
                        rel_id,
                        target,
                        filename,
                        extension,
                        bytes: picture.bytes,
                    });
                }
                continue;
            }
            if ch == '\u{08}' || ch == '\u{02}' {
                // A floating shape anchor, or a note reference whose note body is not read.
                continue;
            }

            let (run_index, direct) = match self.chpx.run_index_at(fc) {
                Some((index, grpprl)) => (Some(index), grpprl),
                None => (None, &[][..]),
            };
            let same_run = current_run
                .as_ref()
                .is_some_and(|(existing, _, _)| *existing == run_index);
            if !same_run {
                flush_current_run(
                    &mut runs_xml,
                    &mut current_run,
                    &mut pending_text,
                    self.fonts,
                );
                let props = resolve_char_props(self.styles, &paragraph_char_base, direct);
                current_run = Some((run_index, props, String::new()));
            }
            let props_size = current_run
                .as_ref()
                .map(|(_, props, _)| props.size)
                .unwrap_or(paragraph_char_base.size);
            max_size = max_size.max(props_size);

            // 0x1E (Word non-breaking hyphen) must stay above the `ch < ' '` control-char guard
            // so it emits U+2011 instead of being dropped; 0x1F and other control chars fall
            // through to the guard and are dropped.
            match ch {
                '\u{0B}' => {
                    flush_text_into(&mut pending_text, &mut current_run.as_mut()?.2);
                    current_run.as_mut()?.2.push_str("<w:br/>");
                }
                '\u{0C}' => {
                    flush_text_into(&mut pending_text, &mut current_run.as_mut()?.2);
                    current_run.as_mut()?.2.push_str("<w:br w:type=\"page\"/>");
                    explicit_page_breaks += 1;
                }
                '\t' => {
                    flush_text_into(&mut pending_text, &mut current_run.as_mut()?.2);
                    current_run.as_mut()?.2.push_str("<w:tab/>");
                    text_chars += 4;
                }
                '\u{1E}' => {
                    pending_text.push('\u{2011}');
                    text_chars += 1;
                }
                ch if ch < ' ' => {}
                other => {
                    pending_text.push(other);
                    text_chars += 1;
                }
            }
        }
        flush_current_run(
            &mut runs_xml,
            &mut current_run,
            &mut pending_text,
            self.fonts,
        );

        self.page_boundaries += explicit_page_breaks;
        self.chars_kept += text_chars;

        let mut xml = String::from("<w:p>");
        let ppr = paragraph_properties_xml(&paragraph_props);
        let mark_rpr = run_properties_xml(&mark_props, self.fonts);
        if !ppr.is_empty() || !mark_rpr.is_empty() {
            xml.push_str("<w:pPr>");
            xml.push_str(&ppr);
            xml.push_str(&mark_rpr);
            xml.push_str("</w:pPr>");
        }
        xml.push_str(&runs_xml);
        xml.push_str("</w:p>");
        self.paragraphs.push(xml);

        // Heuristic page height in twips: average glyph width = max(font_pt * 10, 40), default
        // line = max_size(half-pt) * 12 (1.2 * pt * 20); tab was counted as 4 chars above.
        let font_points = max_size as f32 / 2.0;
        let character_width = (font_points * 10.0).max(40.0);
        let usable_width = (self.section.page_width as f32
            - self.section.margin_left as f32
            - self.section.margin_right as f32
            - paragraph_props.indent_left as f32
            - paragraph_props.indent_right as f32)
            .max(720.0);
        let chars_per_line = (usable_width / character_width).floor().max(8.0);
        let lines = (text_chars as f32 / chars_per_line).ceil().max(1.0);
        let base_line = max_size as f32 * 12.0;
        let line_height = match paragraph_props.line_spacing {
            Some((dya, mult)) if dya > 0 && mult != 0 => base_line * (dya as f32 / 240.0),
            Some((dya, _)) if dya > 0 => dya as f32,
            _ => base_line,
        };
        self.estimated_height +=
            paragraph_props.before as f32 + paragraph_props.after as f32 + lines * line_height;

        // Cut when 3 page boundaries (hard-coded, independent of PAGES_TO_KEEP), height budget,
        // or hard caps trip; `done` waits for a non-table paragraph or row_end so rows stay whole.
        if self.page_boundaries >= 3
            || self.estimated_height >= self.section.content_height() * PAGES_TO_KEEP
            || self.paragraphs.len() >= MAX_PARAGRAPHS
            || self.chars_kept >= MAX_KEPT_CHARS
        {
            self.stop_pending = true;
        }
        if self.stop_pending && (!paragraph_props.in_table || paragraph_props.row_end) {
            self.done = true;
        }
        Some(())
    }

    /// Decode/cache `Data` picture at byte offset; the cache is `offset -> Option` and stores
    /// only the parse result, so a cache hit skips re-parsing but not the budget charge.
    /// CONTRACT: `media_budget` is charged on every call that returns `Some`, matching the
    /// fresh `EmbeddedImage` media part emitted for each 0x01 anchor (repeated Data offsets
    /// therefore pay for every copy); `None` if `Data` is absent, parsing fails, or the charge
    /// would exceed `media_budget`.
    fn picture_at(&mut self, offset: u32) -> Option<PictureBytes> {
        let cached = self.pictures.get(&offset).cloned();
        let picture = match cached {
            Some(found) => found,
            None => {
                let found = if self.cfb.stream_len("Data").is_some() {
                    read_picture(self.cfb, offset)
                } else {
                    None
                };
                self.pictures.insert(offset, found.clone());
                found
            }
        }?;
        let size = picture.bytes.len() as u64;
        if self.media_used.saturating_add(size) > self.media_budget {
            return None;
        }
        self.media_used += size;
        Some(picture)
    }
}

fn flush_current_run(
    runs_xml: &mut String,
    current_run: &mut Option<(Option<usize>, CharProps, String)>,
    pending_text: &mut String,
    fonts: &[String],
) {
    let Some((_, props, mut content)) = current_run.take() else {
        pending_text.clear();
        return;
    };
    flush_text_into(pending_text, &mut content);
    if !content.is_empty() {
        runs_xml.push_str("<w:r>");
        runs_xml.push_str(&run_properties_xml(&props, fonts));
        runs_xml.push_str(&content);
        runs_xml.push_str("</w:r>");
    }
}

fn flush_text_into(pending_text: &mut String, content: &mut String) {
    if !pending_text.is_empty() {
        content.push_str("<w:t xml:space=\"preserve\">");
        content.push_str(&escape_xml(pending_text));
        content.push_str("</w:t>");
        pending_text.clear();
    }
}

fn run_properties_xml(props: &CharProps, fonts: &[String]) -> String {
    // WHY: w:sz/w:szCs are emitted unconditionally (half-points, default 24 = 12 pt) so runs
    // keep original size even when the renderer's defaults differ from the source style sheet.
    // UNIT: `color` is 0x00BBGGRR (low byte red) and is emitted as RRGGBB.
    let mut xml = String::from("<w:rPr>");
    if let Some(font_index) = props.font {
        let name = font_name(fonts, font_index);
        xml.push_str("<w:rFonts w:ascii=\"");
        xml.push_str(&escape_xml(&name));
        xml.push_str("\" w:hAnsi=\"");
        xml.push_str(&escape_xml(&name));
        xml.push_str("\" w:cs=\"");
        xml.push_str(&escape_xml(&name));
        xml.push_str("\"/>");
    }
    if props.bold {
        xml.push_str("<w:b/>");
    }
    if props.italic {
        xml.push_str("<w:i/>");
    }
    if props.strike {
        xml.push_str("<w:strike/>");
    }
    if props.small_caps {
        xml.push_str("<w:smallCaps/>");
    }
    if props.caps {
        xml.push_str("<w:caps/>");
    }
    if props.underline {
        xml.push_str("<w:u w:val=\"single\"/>");
    }
    if props.vert_align == 1 {
        xml.push_str("<w:vertAlign w:val=\"superscript\"/>");
    } else if props.vert_align == 2 {
        xml.push_str("<w:vertAlign w:val=\"subscript\"/>");
    }
    if let Some(color) = props.color {
        let red = color & 0xFF;
        let green = (color >> 8) & 0xFF;
        let blue = (color >> 16) & 0xFF;
        xml.push_str(&format!(
            "<w:color w:val=\"{red:02X}{green:02X}{blue:02X}\"/>"
        ));
    }
    xml.push_str(&format!(
        "<w:sz w:val=\"{}\"/><w:szCs w:val=\"{}\"/>",
        props.size, props.size
    ));
    xml.push_str("</w:rPr>");
    xml
}

fn paragraph_properties_xml(props: &ParagraphProps) -> String {
    let mut xml = String::new();
    if props.keep_next {
        xml.push_str("<w:keepNext/>");
    }
    if props.keep_lines {
        xml.push_str("<w:keepLines/>");
    }
    if props.page_break_before {
        xml.push_str("<w:pageBreakBefore/>");
    }
    if props.before != 0 || props.after != 0 || props.line_spacing.is_some() {
        xml.push_str("<w:spacing");
        if props.before != 0 {
            xml.push_str(&format!(" w:before=\"{}\"", props.before));
        }
        if props.after != 0 {
            xml.push_str(&format!(" w:after=\"{}\"", props.after));
        }
        if let Some((dya, mult)) = props.line_spacing {
            if dya > 0 {
                if mult != 0 {
                    xml.push_str(&format!(" w:line=\"{dya}\" w:lineRule=\"auto\""));
                } else {
                    xml.push_str(&format!(" w:line=\"{dya}\" w:lineRule=\"exact\""));
                }
            }
        }
        xml.push_str("/>");
    }
    if props.indent_left != 0 || props.indent_right != 0 || props.first_line != 0 {
        xml.push_str("<w:ind");
        if props.indent_left != 0 {
            xml.push_str(&format!(" w:left=\"{}\"", props.indent_left));
        }
        if props.indent_right != 0 {
            xml.push_str(&format!(" w:right=\"{}\"", props.indent_right));
        }
        if props.first_line > 0 {
            xml.push_str(&format!(" w:firstLine=\"{}\"", props.first_line));
        } else if props.first_line < 0 {
            xml.push_str(&format!(" w:hanging=\"{}\"", -props.first_line));
        }
        xml.push_str("/>");
    }
    let jc = match props.jc {
        1 => "center",
        2 => "right",
        3..=5 => "both",
        6 => "distribute",
        _ => "",
    };
    if !jc.is_empty() {
        xml.push_str(&format!("<w:jc w:val=\"{jc}\"/>"));
    }
    xml
}

#[derive(Default)]
struct HeaderFooter {
    header: Option<String>,
    footer: Option<String>,
}

/// Read the first section's odd header/footer stories from `PlcfHdd` (FIB pair 11) into
/// minimal header/footer XML parts.
/// PlcfHdd aCP layout: first 6 stories are footnote/endnote separators; section 1's six stories
/// are even header (6), odd header (7), even footer (8), odd footer (9), first header (10),
/// first footer (11). Reads CP[7]..CP[8] (header) and CP[9]..CP[10] (footer) offset by
/// `story_start` (main text + footnote CPs).
/// CONTRACT: table-read failure returns None (caller defaults empty); PLC shorter than 11 CPs
/// returns empty HeaderFooter; `read_story_chars` failure is treated as empty; `story_xml` None
/// omits that part.
fn read_header_footer(
    cfb: &mut CompoundFile,
    table_name: &str,
    table_len: u64,
    pair: (u32, u32),
    pieces: &[Piece],
    story_start: u32,
) -> Option<HeaderFooter> {
    let plc = read_table_part(cfb, table_name, table_len, pair)?;
    if plc.len() < 11 * 4 {
        return Some(HeaderFooter::default());
    }
    let count = plc.len() / 4;
    let position = |index: usize| {
        if index < count {
            u32_at(&plc, index * 4)
        } else {
            None
        }
    };
    let mut out = HeaderFooter::default();
    if let (Some(from), Some(to)) = (position(7), position(8)) {
        if to > from {
            let chars = read_story_chars(cfb, pieces, story_start + from, story_start + to)
                .unwrap_or_default();
            out.header = story_xml(&chars, false).map(|body| {
                format!(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
                     <w:hdr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{body}</w:hdr>"
                )
            });
        }
    }
    if let (Some(from), Some(to)) = (position(9), position(10)) {
        if to > from {
            let chars = read_story_chars(cfb, pieces, story_start + from, story_start + to)
                .unwrap_or_default();
            out.footer = story_xml(&chars, true).map(|body| {
                format!(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
                     <w:ftr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{body}</w:ftr>"
                )
            });
        }
    }
    Some(out)
}

/// Extract `(char, WordDocument byte FC)` for CP range `[from_cp, to_cp)` across `pieces`.
/// UNIT: compressed piece = 1 byte/CP decoded by `windows_1252`; uncompressed = UTF-16LE code
/// units decoded independently (no surrogate-pair assembly, so non-BMP -> U+FFFD per unit).
/// CONTRACT: None on truncated read or accumulated output > 16,384 before a later piece.
fn read_story_chars(
    cfb: &mut CompoundFile,
    pieces: &[Piece],
    from_cp: u32,
    to_cp: u32,
) -> Option<Vec<(char, u32)>> {
    let mut out = Vec::new();
    for piece in pieces {
        let start = piece.cp_start.max(from_cp);
        let end = piece.cp_end.min(to_cp);
        if start >= end {
            continue;
        }
        if out.len() > 16_384 {
            return None;
        }
        let width = if piece.compressed { 1 } else { 2 };
        let first = piece.fc as usize + (start - piece.cp_start) as usize * width;
        let len = (end - start) as usize * width;
        let bytes = cfb.read_stream_range("WordDocument", first as u64, len)?;
        if bytes.len() < len {
            return None;
        }
        if piece.compressed {
            for (offset, &byte) in bytes.iter().enumerate() {
                out.push((windows_1252(byte), (first + offset) as u32));
            }
        } else {
            let mut index = 0usize;
            while index + 1 < len {
                let unit = u16::from_le_bytes([bytes[index], bytes[index + 1]]);
                let ch = char::from_u32(u32::from(unit)).unwrap_or('\u{FFFD}');
                out.push((ch, (first + index) as u32));
                index += 2;
            }
        }
    }
    Some(out)
}

#[derive(Default)]
struct StoryField {
    instruction: String,
    result: String,
    in_result: bool,
}

/// Render header/footer chars as one `<w:p>` (footer centered); strips paragraph/control marks,
/// emits tabs, and interprets field begin 0x13 / separator 0x14 / end 0x15.
/// Only a field whose trimmed ASCII-uppercased instruction's first whitespace-separated token
/// is exactly `PAGE` becomes a literal PAGE field with result 1; other fields (`NUMPAGES`,
/// `PAGEREF`, `PAGENUM`) emit their trimmed result. All paragraph marks are dropped, collapsing
/// a multi-paragraph story into one paragraph. None when no content.
fn story_xml(chars: &[(char, u32)], centered: bool) -> Option<String> {
    let mut content = String::new();
    let mut pending_text = String::new();
    let mut fields: Vec<StoryField> = Vec::new();

    for &(ch, _) in chars {
        if ch == '\u{13}' {
            pending_text_for_content(&mut pending_text, &mut content);
            fields.push(StoryField::default());
            continue;
        }
        if let Some(field) = fields.last_mut() {
            match ch {
                '\u{14}' => field.in_result = true,
                '\u{15}' => {
                    let field = fields.pop().expect("a field is open");
                    let instruction = field.instruction.to_ascii_uppercase();
                    let is_page_field = instruction.split_whitespace().next() == Some("PAGE");
                    if is_page_field {
                        content.push_str(
                            "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>\
                             <w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r>\
                             <w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>\
                             <w:r><w:t>1</w:t></w:r>\
                             <w:r><w:fldChar w:fldCharType=\"end\"/></w:r>",
                        );
                    } else if !field.result.trim().is_empty() {
                        pending_text.push_str(field.result.trim());
                        pending_text_for_content(&mut pending_text, &mut content);
                    }
                }
                '\r' | '\u{07}' | '\u{0B}' | '\u{0C}' => {}
                '\t' => {
                    pending_text_for_content(&mut pending_text, &mut content);
                    content.push_str("<w:r><w:tab/></w:r>");
                }
                c if c < ' ' => {}
                c if field.in_result => field.result.push(c),
                c => field.instruction.push(c),
            }
            continue;
        }
        match ch {
            '\r' | '\u{07}' | '\u{0B}' | '\u{0C}' => {}
            '\t' => {
                pending_text_for_content(&mut pending_text, &mut content);
                content.push_str("<w:r><w:tab/></w:r>");
            }
            c if c < ' ' => {}
            c => pending_text.push(c),
        }
    }
    pending_text_for_content(&mut pending_text, &mut content);
    if content.is_empty() {
        return None;
    }
    let ppr = if centered {
        "<w:pPr><w:jc w:val=\"center\"/></w:pPr>"
    } else {
        ""
    };
    Some(format!("<w:p>{ppr}{content}</w:p>"))
}

fn pending_text_for_content(pending_text: &mut String, content: &mut String) {
    if pending_text.is_empty() {
        return;
    }
    content.push_str("<w:r><w:t xml:space=\"preserve\">");
    content.push_str(&escape_xml(pending_text));
    content.push_str("</w:t></w:r>");
    pending_text.clear();
}

/// Advance the UTF-16LE surrogate state `pending` (a high surrogate carried from the previous
/// code unit, with its own WordDocument byte FC) by one unit `unit` at byte FC `fc`. Returns up
/// to two `(char, fc)` outputs and their count: a valid pair emits its scalar at the high unit's
/// FC; a pending high followed by a non-low unit emits U+FFFD at the high FC and then decodes
/// `unit`; a lone high is stored in `pending` with no output; a lone low emits U+FFFD at its own
/// FC. Carrying `pending` across chunks keeps pairs split at the 16,384-unit chunk boundary.
fn decode_utf16_unit(
    pending: &mut Option<(u16, u32)>,
    unit: u16,
    fc: u32,
) -> ([(char, u32); 2], usize) {
    let mut out = [('\0', 0u32); 2];
    let mut len = 0usize;
    if let Some((high, high_fc)) = pending.take() {
        if (0xDC00..=0xDFFF).contains(&unit) {
            let value = 0x10000 + ((u32::from(high) - 0xD800) << 10) + (u32::from(unit) - 0xDC00);
            out[0] = (char::from_u32(value).unwrap_or('\u{FFFD}'), high_fc);
            return (out, 1);
        }
        out[0] = ('\u{FFFD}', high_fc);
        len = 1;
    }
    if (0xD800..=0xDBFF).contains(&unit) {
        *pending = Some((unit, fc));
    } else if (0xDC00..=0xDFFF).contains(&unit) {
        out[len] = ('\u{FFFD}', fc);
        len += 1;
    } else {
        out[len] = (char::from_u32(u32::from(unit)).unwrap_or('\u{FFFD}'), fc);
        len += 1;
    }
    (out, len)
}

/// Flush a high surrogate still pending at end of story as U+FFFD at its own FC.
fn flush_pending_high(pending: &mut Option<(u16, u32)>) -> Option<(char, u32)> {
    pending.take().map(|(_, fc)| ('\u{FFFD}', fc))
}

fn read_main_story(builder: &mut DocBuilder<'_>, pieces: &[Piece], ccp_text: u32) -> Option<()> {
    let mut next_piece = 0usize;
    let mut cursor_cp = 0u32;
    let mut cursor_fc_offset = 0usize;
    let mut current_piece: Option<(usize, Piece)> = None;
    // High surrogate carried across chunk (or piece) boundaries until its low unit arrives.
    let mut pending_high: Option<(u16, u32)> = None;

    loop {
        if builder.done || builder.failed {
            return Some(());
        }
        if current_piece.is_none() {
            while next_piece < pieces.len() && pieces[next_piece].cp_end <= cursor_cp {
                next_piece += 1;
            }
            let Some(piece) = pieces.get(next_piece).copied() else {
                break;
            };
            if piece.cp_start >= ccp_text {
                break;
            }
            cursor_cp = piece.cp_start.max(cursor_cp);
            if cursor_cp < piece.cp_start {
                cursor_cp = piece.cp_start;
            }
            cursor_fc_offset = (cursor_cp - piece.cp_start) as usize;
            current_piece = Some((next_piece, piece));
        }

        let (piece_index, piece) = current_piece?;
        if cursor_cp >= ccp_text || cursor_cp >= piece.cp_end {
            current_piece = None;
            next_piece = piece_index + 1;
            continue;
        }
        let take_chars = (piece.cp_end.min(ccp_text) - cursor_cp) as usize;
        let width = if piece.compressed { 1 } else { 2 };
        // Read a bounded chunk so a huge piece is never loaded whole; width is 1 byte per CP
        // for compressed pieces and 2 for UTF-16LE.
        let chunk_chars = take_chars.min(16_384);
        let byte_len = chunk_chars.checked_mul(width)?;
        let fc = piece.fc as usize + cursor_fc_offset * width;
        let bytes = builder
            .cfb
            .read_stream_range("WordDocument", fc as u64, byte_len)?;
        if bytes.len() < byte_len {
            return None;
        }

        // UNIT: `char_fc` is the WordDocument byte FC used for CHPX/PAPX lookup (a surrogate
        // pair uses the high unit's FC). A high surrogate at a 16,384-unit chunk boundary stays
        // in `pending_high` for the next chunk (or piece) so split pairs still assemble; a lone
        // high left at story end is flushed as U+FFFD by `flush_pending_high`. Compressed pieces
        // decode 1 byte/CP via cp1252, flushing any carried high surrogate first.
        if piece.compressed {
            if let Some((ch, char_fc)) = flush_pending_high(&mut pending_high) {
                feed_char(builder, ch, char_fc)?;
                if builder.done || builder.failed {
                    return Some(());
                }
            }
            for (index, &byte) in bytes.iter().enumerate().take(chunk_chars) {
                let ch = windows_1252(byte);
                let char_fc = (fc + index) as u32;
                feed_char(builder, ch, char_fc)?;
                if builder.done || builder.failed {
                    return Some(());
                }
            }
        } else {
            // `bytes.len() == byte_len == chunk_chars * 2` after the length check above.
            for (index, pair) in bytes.as_chunks::<2>().0.iter().enumerate() {
                let unit = u16::from_le_bytes(*pair);
                let unit_fc = (fc + index * 2) as u32;
                let (decoded, count) = decode_utf16_unit(&mut pending_high, unit, unit_fc);
                for &(ch, char_fc) in &decoded[..count] {
                    feed_char(builder, ch, char_fc)?;
                    if builder.done || builder.failed {
                        return Some(());
                    }
                }
            }
        }

        cursor_cp += chunk_chars as u32;
        cursor_fc_offset += chunk_chars;
        if cursor_cp >= piece.cp_end.min(ccp_text) {
            current_piece = None;
            next_piece = piece_index + 1;
        }
    }
    if let Some((ch, char_fc)) = flush_pending_high(&mut pending_high) {
        feed_char(builder, ch, char_fc)?;
    }
    Some(())
}

/// Buffer `(ch, fc)`; `\r` and cell mark `\u{07}` close the paragraph via `finish_paragraph`.
/// Hard-fails (`failed = true`) once pending exceeds `MAX_KEPT_CHARS * 2` without a mark.
fn feed_char(builder: &mut DocBuilder<'_>, ch: char, fc: u32) -> Option<()> {
    if ch == '\r' || ch == '\u{07}' {
        builder.finish_paragraph(fc)?;
        return Some(());
    }
    builder.pending.push((ch, fc));
    if builder.pending.len() > MAX_KEPT_CHARS * 2 {
        builder.failed = true;
    }
    Some(())
}

/// Decode one cp1252 byte: 0x80..=0x9F uses the Windows-1252 table (undefined slots
/// 0x81/0x8D/0x8F/0x90/0x9D map to C1 controls U+0081/etc.), other bytes map 1:1 to Unicode.
fn windows_1252(byte: u8) -> char {
    const HIGH: [char; 32] = [
        '\u{20AC}', '\u{0081}', '\u{201A}', '\u{0192}', '\u{201E}', '\u{2026}', '\u{2020}',
        '\u{2021}', '\u{02C6}', '\u{2030}', '\u{0160}', '\u{2039}', '\u{0152}', '\u{008D}',
        '\u{017D}', '\u{008F}', '\u{0090}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}',
        '\u{2022}', '\u{2013}', '\u{2014}', '\u{02DC}', '\u{2122}', '\u{0161}', '\u{203A}',
        '\u{0153}', '\u{009D}', '\u{017E}', '\u{0178}',
    ];
    match byte {
        0x80..=0x9F => HIGH[(byte - 0x80) as usize],
        _ => char::from(byte),
    }
}

/// Decoded inline picture bytes, output extension (`jpg`/`png`/`gif`/`tif`), and EMU display
/// size (`cx`, `cy`; 1 twip = 635 EMU).
#[derive(Clone)]
struct PictureBytes {
    bytes: Vec<u8>,
    extension: &'static str,
    cx: u32,
    cy: u32,
}

/// Read a PICF/BLIP picture from `Data` stream at byte `offset`: u32 lcb at +0 (record size,
/// at least 8 and <= `package_budget`), u16 cbHeader at +4, u16 mm at +6; mm == 0x0066 skips a
/// Pascal name byte+bytes after cbHeader; then searches OfficeArt records for an inline BLIP.
/// CONTRACT: None on short/malformed header, oversized lcb, truncated stream, or no supported
/// inline BLIP; delayed BLIPs in another stream are not followed.
fn read_picture(cfb: &mut CompoundFile, offset: u32) -> Option<PictureBytes> {
    let header = cfb.read_stream_range("Data", u64::from(offset), 8)?;
    if header.len() < 8 {
        return None;
    }
    let lcb = u32_at(&header, 0)? as usize;
    if lcb < 8 || lcb as u64 > package_budget() {
        return None;
    }
    let data = cfb.read_stream_range("Data", u64::from(offset), lcb)?;
    if data.len() < lcb {
        return None;
    }
    let header_len = u16_at(&data, 4)? as usize;
    let mm = u16_at(&data, 6)?;
    if header_len < 8 || header_len > data.len() {
        return None;
    }
    let mut at = header_len;
    if mm == 0x0066 {
        let name_len = *data.get(at)? as usize;
        at = at.checked_add(1 + name_len)?;
    }
    let picture = find_fbse_picture(&data, at, data.len(), 0)?;
    Some(with_goal_size(picture, &data))
}

/// Set EMU display size from PICMID: i16 `dxaGoal`/`dyaGoal` are twips at record +28/+30,
/// scaled by u16 `mx`/`my` at +32/+34 in tenths of a percent (1000 = 100% = 1.0, clamped
/// 0.01..=100.0; non-positive -> 1.0). If either scaled goal is <= 1 twip, both fall back to
/// image pixel size at 96 DPI (15 twips/px), default 96x96 px.
/// UNIT: output EMU = twips * 635 (min 9525 EMU = 1 px at 96 DPI).
fn with_goal_size(mut picture: PictureBytes, data: &[u8]) -> PictureBytes {
    let goal_width = i16_at(data, 28).unwrap_or(0) as f32;
    let goal_height = i16_at(data, 30).unwrap_or(0) as f32;
    let scale = |value: u16| {
        if value > 0 {
            (f32::from(value) / 1000.0).clamp(0.01, 100.0)
        } else {
            1.0
        }
    };
    let mx = scale(u16_at(data, 32).unwrap_or(1000));
    let my = scale(u16_at(data, 34).unwrap_or(1000));
    let mut width_twips = goal_width * mx;
    let mut height_twips = goal_height * my;
    if width_twips <= 1.0 || height_twips <= 1.0 {
        let (width, height) =
            image_dimensions(&picture.bytes, picture.extension).unwrap_or((96, 96));
        width_twips = width as f32 * 15.0;
        height_twips = height as f32 * 15.0;
    }
    picture.cx = (width_twips * 635.0).round().max(9525.0) as u32;
    picture.cy = (height_twips * 635.0).round().max(9525.0) as u32;
    picture
}

/// Walk OfficeArt records `[u16 verInstance, u16 fbt, u32 cb]`: recurse into containers
/// 0xF000..=0xF004, decode `0xF007` FBSE payloads, skip others; depth cap 8; first BLIP wins.
/// CONTRACT: malformed/truncated record ends the search (None); `version_instance` ignored here.
fn find_fbse_picture(
    data: &[u8],
    mut at: usize,
    limit: usize,
    depth: usize,
) -> Option<PictureBytes> {
    if depth > 8 {
        return None;
    }
    while at + 8 <= limit {
        let version_instance = u16_at(data, at)?;
        let kind = u16_at(data, at + 2)?;
        let len = u32_at(data, at + 4)? as usize;
        let start = at + 8;
        let end = start.checked_add(len)?;
        if end > limit {
            break;
        }
        if kind == 0xF007 {
            if let Some(picture) = blip_in_fbse(data, start, end) {
                return Some(picture);
            }
        } else if matches!(kind, 0xF000..=0xF004) {
            if let Some(picture) = find_fbse_picture(data, start, end, depth + 1) {
                return Some(picture);
            }
        }
        let _ = version_instance;
        at = end;
    }
    None
}

/// Extract inline BLIP from FBSE payload: cbName byte at payload+33, BLIP starts at
/// payload+36+cbName; missing name byte/out-of-range returns None.
/// GOTCHA: delayed blip lives in another stream (Word's main stream) and is not followed.
fn blip_in_fbse(data: &[u8], start: usize, end: usize) -> Option<PictureBytes> {
    let name_len = *data.get(start + 33)? as usize;
    let inline = start.checked_add(36 + name_len)?;
    if inline < end {
        return blip_at(data, inline, end);
    }
    None
}

/// Decode OfficeArt BLIP record at `at` (`u16 verInstance`, `u16 fbt`, `u32 cb`); `instance =
/// verInstance >> 4`. Supported `(fbt, instance & !1)`: jpg {0xF01D,0xF02A} x {0x46A,0x6E2},
/// png (0xF01E,0x6E0), tif (0xF029,0x6E4); others None. Payload skips 16-byte UID + optional
/// 16-byte second UID (instance & 1) + 1 tag byte. A png-labelled payload starting "GIF8" is
/// relabeled gif.
fn blip_at(data: &[u8], at: usize, limit: usize) -> Option<PictureBytes> {
    if at + 8 > limit {
        return None;
    }
    let version_instance = u16_at(data, at)?;
    let kind = u16_at(data, at + 2)?;
    let len = u32_at(data, at + 4)? as usize;
    let start = at + 8;
    let end = start.checked_add(len)?;
    if end > limit {
        return None;
    }
    let instance = version_instance >> 4;
    let extension = match (kind, instance & !1) {
        (0xF01D | 0xF02A, 0x46A | 0x6E2) => "jpg",
        (0xF01E, 0x6E0) => "png",
        (0xF029, 0x6E4) => "tif",
        _ => return None,
    };
    let skip = 16 + if instance & 1 == 1 { 16 } else { 0 } + 1;
    let bytes = data.get(start + skip..end)?;
    if bytes.is_empty() {
        return None;
    }
    let extension = if extension == "png" && bytes.starts_with(b"GIF8") {
        "gif"
    } else {
        extension
    };
    Some(PictureBytes {
        bytes: bytes.to_vec(),
        extension,
        cx: 0,
        cy: 0,
    })
}

/// Pixel dimensions from PNG IHDR (BE u32 at +16/+20), GIF screen descriptor (LE u16 at
/// +6/+8), or JPEG SOF; None for unsupported/short/invalid. TIFF is not parsed.
fn image_dimensions(bytes: &[u8], extension: &str) -> Option<(u32, u32)> {
    match extension {
        "png" if bytes.len() >= 24 => {
            let width = u32::from_be_bytes([bytes[16], bytes[17], bytes[18], bytes[19]]);
            let height = u32::from_be_bytes([bytes[20], bytes[21], bytes[22], bytes[23]]);
            (width > 0 && height > 0).then_some((width, height))
        }
        "gif" if bytes.len() >= 10 => {
            let width = u16::from_le_bytes([bytes[6], bytes[7]]) as u32;
            let height = u16::from_le_bytes([bytes[8], bytes[9]]) as u32;
            (width > 0 && height > 0).then_some((width, height))
        }
        "jpg" => jpeg_dimensions(bytes),
        _ => None,
    }
}

/// Find first JPEG SOF marker (C0..CF except C4/C8/CC): segment payload is precision u8 at +2,
/// height BE at +3, width BE at +5; segments advance by their 2-byte big-endian length.
fn jpeg_dimensions(bytes: &[u8]) -> Option<(u32, u32)> {
    let mut at = 2usize;
    while at + 4 <= bytes.len() {
        if bytes[at] != 0xFF {
            at += 1;
            continue;
        }
        let marker = bytes[at + 1];
        at += 2;
        if marker == 0xD8 || marker == 0xD9 || marker == 0x01 || (0xD0..=0xD7).contains(&marker) {
            continue;
        }
        if at + 2 > bytes.len() {
            return None;
        }
        let len = u16::from_be_bytes([bytes[at], bytes[at + 1]]) as usize;
        if len < 2 || at + len > bytes.len() {
            return None;
        }
        if matches!(
            marker,
            0xC0 | 0xC1
                | 0xC2
                | 0xC3
                | 0xC5
                | 0xC6
                | 0xC7
                | 0xC9
                | 0xCA
                | 0xCB
                | 0xCD
                | 0xCE
                | 0xCF
        ) {
            if len < 7 {
                return None;
            }
            let height = u16::from_be_bytes([bytes[at + 3], bytes[at + 4]]) as u32;
            let width = u16::from_be_bytes([bytes[at + 5], bytes[at + 6]]) as u32;
            return (width > 0 && height > 0).then_some((width, height));
        }
        at += len;
    }
    None
}

/// Zip `entries` deflated into temp path `target.with_extension("writing")`, then rename to
/// `target`. CONTRACT: rejects total uncompressed bytes > package_budget() before touching
/// target; temp file removed on failure; existing target unchanged unless rename succeeds.
fn write_minimal_package(target: &Path, entries: &[(String, Vec<u8>)]) -> Option<()> {
    let total: u64 = entries.iter().try_fold(0u64, |total, (_, bytes)| {
        total.checked_add(bytes.len() as u64)
    })?;
    if total > package_budget() {
        return None;
    }
    let writing = target.with_extension("writing");
    let _ = std::fs::remove_file(&writing);
    let result = (|| -> Option<()> {
        let file = File::create(&writing).ok()?;
        let mut writer = ZipWriter::new(file);
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        for (name, bytes) in entries {
            writer.start_file(name.as_str(), options).ok()?;
            writer.write_all(bytes).ok()?;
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

// Little-endian bounded readers for FIB/table fields; None when any byte is out of range.
fn u16_at(data: &[u8], offset: usize) -> Option<u16> {
    data.get(offset..offset + 2)
        .map(|bytes| u16::from_le_bytes([bytes[0], bytes[1]]))
}

fn i16_at(data: &[u8], offset: usize) -> Option<i16> {
    data.get(offset..offset + 2)
        .map(|bytes| i16::from_le_bytes([bytes[0], bytes[1]]))
}

fn u32_at(data: &[u8], offset: usize) -> Option<u32> {
    data.get(offset..offset + 4)
        .map(|bytes| u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

fn i32_at(data: &[u8], offset: usize) -> Option<i32> {
    data.get(offset..offset + 4)
        .map(|bytes| i32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

#[cfg(test)]
mod tests;
