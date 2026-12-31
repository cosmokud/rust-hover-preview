use super::*;
use std::path::PathBuf;

/// `(section, key) -> PreviewType` map for every row in `lists::LISTS`.
///
/// INVARIANT: covers every `LISTS` row; a new row missing here panics in `kind_of_section`.
/// `[text] extensions` and `[text] names` are the only pair sharing a section: both map to
/// `PreviewType::Text` (`named_as` asks both). Every other row is one section to one kind.
/// `[ffmpeg]` maps to `Videos`: the two video rows select the engine, not the kind.
/// WHY here and not on `List`: which kind a row belongs to is policy, not row data; `List` has
/// no kind field.
const KIND_OF_SECTION: &[(&str, &str, PreviewType)] = &[
    ("archive", "extensions", PreviewType::Archives),
    ("audio", "extensions", PreviewType::Audio),
    ("calibre", "extensions", PreviewType::Calibre),
    ("design", "extensions", PreviewType::Design),
    ("ebook", "extensions", PreviewType::Ebook),
    ("f3d", "extensions", PreviewType::Models),
    ("ffmpeg", "extensions", PreviewType::Videos),
    ("font", "extensions", PreviewType::Fonts),
    ("image", "extensions", PreviewType::Images),
    ("libre", "extensions", PreviewType::Libre),
    ("magick", "extensions", PreviewType::Magick),
    ("office", "extensions", PreviewType::Document),
    ("peazip", "extensions", PreviewType::Peazip),
    ("text", "extensions", PreviewType::Text),
    ("text", "names", PreviewType::Text),
    ("vector", "extensions", PreviewType::Vector),
    ("video", "extensions", PreviewType::Videos),
];

/// Every shipped list's entries as synthetic paths, grouped by `PreviewType` via `KIND_OF_SECTION`.
///
/// Extension rows (`Entries::Bare`/`Hashed`/`Compound`) are probed as `preview.<entry>`
/// (`preview.tar.gz` for the archive compound entry); `Entries::Name` rows are probed as both
/// `<name>` and `.<name>` because `src/formats/text_formats.rs::lookup_name` strips leading
/// dots (`.gitignore` and `gitignore` are one entry).
/// Walks `lists::LISTS` so a new row is covered without editing this helper.
fn shipped_lists(config: &AppConfig) -> Vec<(PreviewType, Vec<PathBuf>)> {
    let mut lists: Vec<(PreviewType, Vec<PathBuf>)> = Vec::new();

    for list in crate::formats::lists::LISTS {
        let kind = kind_of_section(list);

        // Extension rows: `preview.<entry>` (compound `tar.gz` -> `preview.tar.gz`).
        // Name rows: `<name>` and `.<name>`; `lookup_name` strips leading dots, so both hit.
        let paths = match list.entries {
            crate::formats::lists::Entries::Name => list
                .entries(config)
                .iter()
                .flat_map(|name| [PathBuf::from(name), PathBuf::from(format!(".{name}"))])
                .collect(),
            _ => list
                .entries(config)
                .iter()
                .map(|name| PathBuf::from(format!("preview.{name}")))
                .collect(),
        };

        match lists.iter_mut().find(|(held, _)| *held == kind) {
            Some((_, already)) => already.extend(paths),
            None => lists.push((kind, paths)),
        }
    }

    lists
}

/// `KIND_OF_SECTION` lookup for a `List` row; panics on an unlisted `(section, key)` row.
fn kind_of_section(list: &crate::formats::lists::List) -> PreviewType {
    KIND_OF_SECTION
        .iter()
        .find(|(section, key, _)| *section == list.section && *key == list.key)
        .map(|(_, _, kind)| *kind)
        .unwrap_or_else(|| {
            panic!(
                "`[{}] {}` is a list this test does not name, so nothing here says what \
                 kind its names belong to",
                list.section, list.key
            )
        })
}

/// Distinct `PreviewType`s whose `lists::LISTS` row claims `path`.
///
/// Asks each row's own `List::claims` (`Entries` dispatch: extension, compound suffix, or
/// whole-name lookup) instead of comparing paths: `[text] names` and an extension row are two
/// lookups for one file, and `preview.tar.gz` is claimed by `[archive]` (compound `tar.gz`) and
/// `[peazip]` (extension `gz`) though the paths differ. Same-kind rows collapse to one entry.
fn kinds_claiming(path: &Path, config: &AppConfig) -> Vec<PreviewType> {
    let mut kinds: Vec<PreviewType> = Vec::new();

    for list in crate::formats::lists::LISTS {
        if list.claims(path, config) {
            let kind = kind_of_section(list);

            if !kinds.contains(&kind) {
                kinds.push(kind);
            }
        }
    }

    kinds
}

/// Deliberate two-list overlaps: `(path name, expected kind)`.
///
/// INVARIANT: every shipped name claimed by more than one kind is listed here, and each listed
/// name is still claimed by more than one kind (a stale entry fails the test). Any other overlap
/// would make a file's preview depend on `CLAIMS` order rather than on its name.
/// The winner recorded is the name-level answer: normally the kind `CLAIMS` asks first, except
/// `ts`/`mts`, where a file without MPEG-TS packets falls through to `Text`
/// (`routing::claim_video` -> `video_formats::matches_any_video_list`).
/// This table holds NAME answers only. A file's bytes can override them before list order is
/// consulted (`content_type::GUARDS` for `vhd`/`dif`; the `Asked::File` video probe for
/// `ts`/`mts`); `routing::resolve` applies both and `HoverFacts` reads its route.
const SHARED: &[(&str, PreviewType)] = &[
    // `.ts`/`.mts`: MPEG-TS in `[video]` + `[ffmpeg]`, TypeScript in `[text] extensions`.
    // GOTCHA: a file without MPEG-TS sync packets falls through `claim_video` to `Text`
    // (see `video_formats::has_mpegts_packets`), so the name-level winner is `Text`.
    ("preview.ts", PreviewType::Text),
    ("preview.mts", PreviewType::Text),
    // `.dif`: DV stream in `[ffmpeg]`, DIF spreadsheet in `[libre]`; `claim_video` asks first,
    // so the name answer is `Videos`. GOTCHA: text-head bytes answer `Kind(Libre)` in
    // `content_type::probe::GUARDS` (`matchers::spreadsheet_or_dv_stream`) before list order;
    // a DV signature (`1F 07 00 3F`) is caught earlier by `signatures::SIGNATURES`.
    ("preview.dif", PreviewType::Videos),
    // `.vhd`: Virtual PC disk image in `[peazip]`, VHDL source in `[text] extensions`;
    // `claim_peazip` asks before `claim_text`, so the name answer is `Peazip`. Text-head bytes
    // answer `Kind(Text)` via `matchers::vhdl_source_or_disk_image` (`GUARDS`); a binary image
    // (dynamic `conectix` signature, or fixed raw data with NULs) stays with `[peazip]`.
    ("preview.vhd", PreviewType::Peazip),
    // `.mpc`: Musepack sound in `[audio]`, ImageMagick persistent cache in `[magick]`;
    // `claim_audio` asks first, so the name answer is `Audio`. Bytes settle a real file:
    // `id=ImageMagick` (the `miff` signature) -> `Content::Kind(Magick)`; `MPCK`/`MP+` -> the
    // Musepack signature; `HoverFacts::is_audio` returns false for `Kind(Magick)` regardless
    // of list order.
    ("preview.mpc", PreviewType::Audio),
    // `.tar.gz`: `[archive]` compound entry `tar.gz` matches the name suffix; `[peazip]` sees
    // extension `gz`. `claim_archives` asks before `claim_peazip`, so `Archives` wins and
    // `peazip_formats::is_peazip_file` excludes archive-claimed names from the engine.
    ("preview.tar.gz", PreviewType::Archives),
    // `.dxf`: `[libre]` (2D sheet) and `[f3d]` (3D mesh). Name answer is `Libre`
    // (`claim_libre` asks first and declines only when `claim_models` can succeed).
    // Bytes decide a real file via `model_formats/dxf.rs::is_3d` (`3DFACE`, or `POLYLINE`
    // flags 8/16/64); nonexistent `preview.dxf` has no geometry, so `claims_content` is false
    // and the router also answers `Libre`.
    ("preview.dxf", PreviewType::Libre),
];

/// Every shipped list name reaches the kind its `KIND_OF_SECTION` row names, and every
/// two-list overlap reaches `SHARED`'s winner.
///
/// Pins the router (`kind_of`) and the per-kind gate (`named_as`) to one answer per shipped
/// name; `SHARED` is asserted minimal (each entry still claimed by >=2 kinds).
#[test]
fn every_shipped_name_reaches_the_kind_its_list_is_written_for() {
    let config = AppConfig {
        text_dont_preview_secrets: false,
        ..Default::default()
    };
    let lists = shipped_lists(&config);
    let mut unexpected: Vec<String> = Vec::new();

    for (kind, paths) in &lists {
        for path in paths {
            let name = path
                .file_name()
                .and_then(|name| name.to_str())
                .expect("a file name");

            let owners = kinds_claiming(path, &config);

            let expected = match SHARED.iter().find(|(shared, _)| *shared == name) {
                Some((_, winner)) => *winner,
                None if owners.len() > 1 => {
                    unexpected.push(format!(
                        "{name}: {kind:?} list and another list both claim it, and it is not \
                         written down in SHARED"
                    ));
                    continue;
                }
                None => *kind,
            };

            let reached = kind_of(path, &config);
            if reached != Some(expected) {
                unexpected.push(format!(
                    "{name}: the {kind:?} list's, reached {reached:?}, expected {expected:?}"
                ));
                continue;
            }

            // INVARIANT: the reached kind's own `named_as` row also claims the name. `named_as`
            // is the per-kind single-row answer (exhaustive match; a wrong row claims wrong
            // names or nothing) used by preview gating (`previewed_as`) and layout; this
            // replaces the per-module `is_<kind>_file` copies that previously drifted from
            // `kind_of`.
            if let Some(reached) = reached {
                if !named_as(path, &config, reached) {
                    unexpected.push(format!(
                        "{name}: the router calls it {reached:?} and its own lists do not \
                         claim it, so nothing gated would be drawn"
                    ));
                }
            }
        }
    }

    assert!(
        unexpected.is_empty(),
        "names reached a kind their list is not written for:\n  {}",
        unexpected.join("\n  ")
    );

    // INVARIANT: every `SHARED` entry is still claimed by >= 2 kinds; a stale entry is an
    // exception the table no longer needs and would hide a real one. (`cdr` once outlived its
    // second list.)
    let stale: Vec<String> = SHARED
        .iter()
        .map(|(shared, _)| (*shared, kinds_claiming(Path::new(shared), &config)))
        .filter(|(_, owners)| owners.len() < 2)
        .map(|(shared, owners)| format!("{shared}: only {owners:?} claims it now"))
        .collect();

    assert!(
        stale.is_empty(),
        "names in SHARED that are no longer in two lists:\n  {}",
        stale.join("\n  ")
    );
}

/// `page_of` answers the `Ebook` half for every shipped `[ebook]` name: `Page::Pdf` only for
/// the page spellings (`pdf`/`pdfa`/`epdf`), `Page::Comic` for comic containers.
///
/// Pins the half `native_formats::page_job` turns into `NativeJob::Pdf`/`Comic`; both halves
/// must be present or the test proves nothing. `kind_of` must still answer `Ebook` either way.
#[test]
fn every_shipped_book_name_reaches_the_half_its_spelling_settles() {
    let config = AppConfig::default();

    // Names come from `lists::EBOOK`; the page tier mirrors
    // `src/formats/ebook_formats.rs::page_spelling` (`pdf`/`pdfa`/`epdf`), so a new spelling
    // there must be added here too.
    let expected: Vec<(String, Page)> = lists::EBOOK
        .entries(&config)
        .iter()
        .map(|name| {
            let page = matches!(name.trim_start_matches('.'), "pdf" | "pdfa" | "epdf");
            (name.clone(), if page { Page::Pdf } else { Page::Comic })
        })
        .collect();

    assert!(
        expected.len() >= 2,
        "the book list has to carry a page and a comic for this to be worth saying"
    );

    let mut wrong: Vec<String> = Vec::new();
    let mut saw_page = false;
    let mut saw_comic = false;

    for (name, expected) in &expected {
        let path = PathBuf::from(format!("book.{name}"));
        let reached = page_of(&path, &config, None);

        match reached {
            Page::Pdf => saw_page = true,
            Page::Comic => saw_comic = true,
        }

        if reached != *expected {
            wrong.push(format!(
                "`{name}` is a page's spelling, read as {reached:?}"
            ));
        }

        // Half picks the reader (`NativeJob::Pdf` vs `Comic`); the kind stays `Ebook` for both.
        assert_eq!(
            kind_of(&path, &config),
            Some(PreviewType::Ebook),
            "`{name}` is the book kind's whichever half it is"
        );
    }

    assert!(
        saw_page && saw_comic,
        "the list has to hold both halves or this proves nothing about telling them apart"
    );
    assert!(
        wrong.is_empty(),
        "a book's spelling read as the wrong half of the kind:\n  {}",
        wrong.join("\n  ")
    );
}

/// `drawing_of` splits shipped `[vector]` + `[image]` names: `Svg` only for `svg`/`svgz`
/// (reached as `Vector`), every other name `Replayed` (reached as its own list's kind).
///
/// Pins: at least one `Svg` and one `Replayed` name exist; `kind_of` returns `Vector` for
/// SVG names and the listed kind otherwise; no name listed in `[image]` is reached as
/// `Vector` (an SVG left in `[image]` would be redirected by
/// `src/formats/routing.rs::claim_images`; shipped `[image]` has none).
/// Note: the `half == expected_half` assert compares `half` with a value derived from `half`
/// and is tautological — the real checks are `kind_of` vs `expected_kind` and the `[image]`
/// guard below.
#[test]
fn every_shipped_drawing_name_reaches_one_half_and_the_list_agrees() {
    let config = AppConfig::default();

    let mut wrong: Vec<String> = Vec::new();
    let mut saw_svg = false;
    let mut saw_replayed = false;

    // Shipped drawing-like names from `lists::VECTOR` and `lists::IMAGE` with their list kind.
    let shipped: Vec<(String, PreviewType)> = lists::VECTOR
        .entries(&config)
        .iter()
        .map(|name| (name.clone(), PreviewType::Vector))
        .chain(
            lists::IMAGE
                .entries(&config)
                .iter()
                .map(|name| (name.clone(), PreviewType::Images)),
        )
        .collect();

    for (name, listed_as) in shipped {
        let path = PathBuf::from(format!("drawing.{name}"));
        let half = drawing_of(&path);
        let reached = kind_of(&path, &config);

        let (expected_half, expected_kind) = match half {
            Drawing::Svg => {
                saw_svg = true;
                (Drawing::Svg, PreviewType::Vector)
            }
            Drawing::Replayed => {
                saw_replayed = true;
                (Drawing::Replayed, listed_as)
            }
        };

        assert_eq!(
            half, expected_half,
            "`{name}`'s own half, which is what both tables read"
        );

        if let Some(reached) = reached {
            if reached != expected_kind {
                wrong.push(format!(
                    "`{name}` is the {expected_kind:?} kind's half, reached {reached:?}"
                ));
            }
        }

        // INVARIANT: no shipped `[image]` name is reached as `Vector`; a `[image]` name that
        // `drawing_of` calls `Svg` (explicit `svg` entry) would be redirected here by
        // `claim_images`, so shipped lists must not carry one.
        if reached == Some(PreviewType::Vector) && listed_as == PreviewType::Images {
            wrong.push(format!(
                "`{name}` was reached as a drawing through the image list, which is the \
                 one direction that order allows"
            ));
        }
    }

    assert!(
        saw_svg && saw_replayed,
        "the shipped names have to carry both halves or this proves nothing about telling \
         them apart"
    );
    assert!(
        wrong.is_empty(),
        "a drawing's name reached a kind its half is not:\n  {}",
        wrong.join("\n  ")
    );
}

/// `[image]` is the master bucket for pictures Windows/WIC decodes and only for those.
///
/// Pins the WIC codec spellings added to `[image]` (see
/// `src/formats/lists/built_ins.rs::IMAGE_EXTENSIONS_BEFORE_THE_WIC_SPELLINGS`) plus camera
/// raws, `cur`, `rle`; each is `Images` by name and not `Magick`. Non-pictures stay elsewhere
/// (`xcf`/`dcm`/`miff`/`jp2` -> `Magick`, `emf`/`wmf` -> `Vector`, `rtf` -> `Text`). Also pins
/// `chain`: `Images = [Native, ImageMagick]`, `Magick = [ImageMagick]`, `Models = [F3d]`.
#[test]
fn the_pictures_windows_decodes_are_the_picture_lists() {
    let config = AppConfig::default();

    for name in [
        // WIC/Windows-codec spellings (`dib`, `exif`, `heics`, `heifs`, `avcs`, `avifs`, `hif`,
        // `icon`, `jxr`, `wdp`).
        "picture.dib",
        "picture.exif",
        "picture.heics",
        "picture.heifs",
        "picture.avcs",
        "picture.avifs",
        "picture.hif",
        "picture.icon",
        "picture.jxr",
        "picture.wdp",
        // Camera raws, `cur`, `rle`: moved from `[magick]` to `[image]` (WIC decodes them).
        "shot.3fr",
        "shot.arw",
        "shot.cr2",
        "shot.cr3",
        "shot.crw",
        "shot.dcr",
        "shot.dng",
        "shot.erf",
        "shot.fff",
        "shot.iiq",
        "shot.k25",
        "shot.kdc",
        "shot.mef",
        "shot.mos",
        "shot.mrw",
        "shot.nef",
        "shot.nrw",
        "shot.orf",
        "shot.pef",
        "shot.raf",
        "shot.raw",
        "shot.rw2",
        "shot.rwl",
        "shot.sr2",
        "shot.srf",
        "shot.srw",
        "shot.x3f",
        "cursor.cur",
        "bitmap.rle",
    ] {
        let path = Path::new(name);

        assert_eq!(
            kind_of_name(path, &config),
            Some(PreviewType::Images),
            "`{name}` is a picture, and its name is what says so"
        );
        assert!(
            named_as(path, &config, PreviewType::Images),
            "`{name}` is the picture list's"
        );
        assert!(
            !named_as(path, &config, PreviewType::Magick),
            "and not the image converter's as well: a name sits in exactly one list"
        );
    }

    // Non-pictures stay other kinds' even though ImageMagick could rasterise them:
    // `xcf`/`dcm`/`miff`/`jp2` -> `Magick`, `emf`/`wmf` -> `Vector`, `rtf` -> `Text`.
    for (name, kind) in [
        ("picture.xcf", PreviewType::Magick),
        ("scan.dcm", PreviewType::Magick),
        ("picture.miff", PreviewType::Magick),
        ("still.jp2", PreviewType::Magick),
        ("drawing.emf", PreviewType::Vector),
        ("drawing.wmf", PreviewType::Vector),
    ] {
        let path = Path::new(name);

        assert_eq!(
            kind_of_name(path, &config),
            Some(kind),
            "`{name}` is the {kind:?} kind's"
        );
        assert!(
            !named_as(path, &config, PreviewType::Images),
            "`{name}` is not a picture of the master list"
        );
    }

    // `rtf` stays `Text` (paged text, not `[image]`).
    assert_eq!(
        kind_of_name(Path::new("page.rtf"), &config),
        Some(PreviewType::Text),
        "a `.rtf` is a page of text"
    );

    // `chain(Images) = [Native, ImageMagick]`; `chain(Magick) = [ImageMagick]` only.
    assert_eq!(
        chain(PreviewType::Images),
        &[Reader::Native, Reader::ImageMagick],
        "a picture is the readers of this app first"
    );
    assert_eq!(
        chain(PreviewType::Magick),
        &[Reader::ImageMagick],
        "the engine's own names have no reader in front of it"
    );

    // `.stl` is `Models` by name only (sole reader `F3d`), and no other kind's `named_as`.
    let model = Path::new("model.stl");
    assert_eq!(
        kind_of_name(model, &config),
        Some(PreviewType::Models),
        "a `.stl` is a model"
    );
    assert_eq!(
        chain(PreviewType::Models),
        &[Reader::F3d],
        "and what draws one is the installed renderer or nothing"
    );
    assert!(named_as(model, &config, PreviewType::Models));
    for other in [
        PreviewType::Images,
        PreviewType::Vector,
        PreviewType::Design,
        PreviewType::Magick,
    ] {
        assert!(
            !named_as(model, &config, other),
            "a model is not the {other:?} kind's as well: a name sits in exactly one list"
        );
    }
}

/// `Models` needs name AND content: `kind_of_name` claims a `.bin` from `[f3d]`, but a file whose
/// head fails `model_formats::claims_content` routes to `None` (`Asked::File`), so nothing
/// launches f3d for it.
///
/// Positive cases: TerraScan `.bin` header (version 20020715, identifier 970401) and a
/// `solid`-prefixed `.stl`; negative: junk `.bin` -> no kind and `Reader::F3d` absent from
/// `readers_for`.
#[test]
fn a_model_is_the_kind_its_own_head_confirms_and_no_other() {
    let config = crate::config::config::AppConfig::default();
    let folder = std::env::temp_dir().join("rust-hover-preview-model-route");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let junk = folder.join("not-a-cloud.bin");
    std::fs::write(&junk, [0x9Au8, 0x7F, 0x01, 0x00].repeat(64)).expect("a file of junk");
    assert_eq!(
        kind_of_name(&junk, &config),
        Some(PreviewType::Models),
        "the name is still a model's: that half of the question has not changed"
    );
    assert_ne!(
        kind_of_with_facts(&junk, &config, None),
        Some(PreviewType::Models),
        "and the file is not one, so the viewer is never started for it"
    );
    let readers = kind_of_with_facts(&junk, &config, None)
        .map_or_else(Vec::new, |kind| readers_for(kind, &junk, &config));
    assert!(
        !readers.contains(&Reader::F3d),
        "nothing of that route asks the viewer about a file that is not a model"
    );

    // TerraScan header prefix for `model_formats.rs::terrasolid`: version 20020715 at byte 4
    // (little-endian), identifier 970401 at byte 8; 64 zero bytes pad the rest.
    let cloud = folder.join("a-cloud.bin");
    let mut head = b"8\x00\x00\x00\xeb\x7d\x31\x01\xa1\xce\x0e\x00".to_vec();
    head.extend_from_slice(&[0u8; 64]);
    std::fs::write(&cloud, &head).expect("a point cloud");
    assert_eq!(
        kind_of_with_facts(&cloud, &config, None),
        Some(PreviewType::Models),
        "a file whose header carries PDAL's version and identifier is the point cloud its name promised"
    );

    let mesh = folder.join("a-mesh.stl");
    std::fs::write(&mesh, b"solid cube\nendsolid cube\n").expect("an ascii mesh");
    assert_eq!(
        kind_of_with_facts(&mesh, &config, None),
        Some(PreviewType::Models),
        "an ascii mesh is a model by its name and by its front together"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// For a real file (`Asked::File`), `.dxf` routes to `Models` only when f3d is available, the
/// `3D` gate is open, and `src/formats/model_formats/dxf.rs::is_3d` finds a `3DFACE` or a
/// `POLYLINE` with flags 8/16/64; otherwise `Libre`.
///
/// Group-code scan, not text search: a `3DFACE` used as a TEXT/layer value is not an entity,
/// ACIS entities (`3DSOLID`/`REGION`) are not 3D geometry for the importer, a 2D `POLYLINE`
/// (flags 1) is a sheet, and scanning stops at `SCAN_BYTES`/`SCAN_PAIRS`. Binary DXF fails
/// `ascii_dxf` and stays `Libre`. No viewer (`f3d_render::available_in`, `3D` gate, or empty
/// `[f3d]`) -> `Libre`.
#[test]
fn a_drawing_is_the_kind_of_geometry_its_own_group_codes_name() {
    // Minimal DXF: HEADER (`$ACADVER` AC1015) + ENTITIES section wrapping `entities`.
    fn drawing(entities: &str) -> String {
        format!(
            "0\nSECTION\n2\nHEADER\n9\n$ACADVER\n1\nAC1015\n0\nENDSEC\n\
             0\nSECTION\n2\nENTITIES\n{entities}0\nENDSEC\n0\nEOF\n"
        )
    }

    let folder = std::env::temp_dir().join("rust-hover-preview-dxf-route");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // Fake installed viewer: `f3d_path` points at an existing file, which is all
    // `f3d_render::available_in` checks (filesystem lookup only; routing never launches f3d).
    let program = folder.join("f3d.exe");
    std::fs::write(&program, b"not a viewer, and never begun").expect("a program");
    let config = AppConfig {
        f3d_path: program.to_string_lossy().into_owned(),
        ..Default::default()
    };
    assert!(
        f3d_render::available_in(&config),
        "the faked machine is one with the viewer on it"
    );

    let written = |name: &str, body: &str| {
        let path = folder.join(name);
        std::fs::write(&path, body).expect("a drawing");

        path
    };

    // Verbatim DXF right-justifies group codes in 3 columns (`  0\r\nSECTION`); `ascii_dxf`
    // allows a BOM plus up to `DXF_CODE_PAD` (4) spaces/tabs before `0\r\nSECTION`, and the
    // body scan trims each code line before parsing.
    for (name, body, kind) in [
        (
            "a-padded-face.dxf",
            "  0\r\nSECTION\r\n  2\r\nENTITIES\r\n  0\r\n3DFACE\r\n  8\r\n0\r\n  0\r\nENDSEC\r\n  0\r\nEOF\r\n",
            PreviewType::Models,
        ),
        (
            "a-padded-sheet.dxf",
            "  0\r\nSECTION\r\n  2\r\nENTITIES\r\n  0\r\nLWPOLYLINE\r\n 90\r\n2\r\n  0\r\nENDSEC\r\n  0\r\nEOF\r\n",
            PreviewType::Libre,
        ),
    ] {
        let path = written(name, body);

        assert_eq!(
            kind_of_with_facts(&path, &config, None),
            Some(kind),
            "`{name}` is spaced the way a drawing written verbatim is, and is the same file"
        );
    }

    // One entity per case so a regression names the entity that stopped being f3d's.
    for (name, entities) in [
        ("a-face.dxf", "0\n3DFACE\n8\n0\n10\n0\n11\n1\n"),
        ("a-3d-polyline.dxf", "0\nPOLYLINE\n66\n1\n70\n8\n"),
        ("a-mesh.dxf", "0\nPOLYLINE\n66\n1\n70\n16\n"),
        ("a-polyface.dxf", "0\nPOLYLINE\n66\n1\n70\n64\n"),
        // Mixed `3DFACE` + `MTEXT` + `DIMENSION`: annotations are ignored, geometry wins.
        (
            "a-labelled-solid.dxf",
            "0\nMTEXT\n1\nplate 3\n0\n3DFACE\n8\n0\n0\nDIMENSION\n70\n32\n",
        ),
    ] {
        let path = written(name, &drawing(entities));

        assert_eq!(
            kind_of_with_facts(&path, &config, None),
            Some(PreviewType::Models),
            "`{name}` holds geometry the viewer reads, so it is a model"
        );
        assert_eq!(
            chain(PreviewType::Models),
            &[Reader::F3d],
            "and what draws a model is the viewer or nothing"
        );
    }

    for (name, entities) in [
        (
            "a-sheet.dxf",
            "0\nLWPOLYLINE\n90\n4\n70\n0\n0\nARC\n10\n0\n0\nTEXT\n1\nplate 3\n",
        ),
        // ACIS solids (`3DSOLID`, `REGION`): importer cannot read them, so `Libre`.
        ("an-acis-body.dxf", "0\n3DSOLID\n70\n1\n0\nREGION\n70\n1\n"),
        // `3DFACE` as group 8 (layer) / group 1 (TEXT) value: a label, not an entity.
        ("a-labelled-sheet.dxf", "0\nTEXT\n8\n3DFACE\n1\n3DFACE\n"),
        // 2D `POLYLINE` (flags 1): no 3D flag bit, so a sheet.
        ("a-flat-polyline.dxf", "0\nPOLYLINE\n70\n1\n"),
        // Filler exceeds `SCAN_PAIRS` (20,000 pairs = 10,000 TEXT entities, 160 KB) before the
        // trailing `3DFACE` and before `SCAN_BYTES` (256 KiB), so `Libre`.
        (
            "a-sheet-past-the-bound.dxf",
            &format!(
                "{}{}",
                "0\nTEXT\n1\nfiller\n".repeat(40_000),
                "0\n3DFACE\n8\n0\n"
            ),
        ),
    ] {
        let path = written(name, &drawing(entities));

        assert_eq!(
            kind_of_with_facts(&path, &config, None),
            Some(PreviewType::Libre),
            "`{name}` holds nothing the viewer draws, so it is the render engine's sheet"
        );
        assert_eq!(
            chain(PreviewType::Libre),
            &[Reader::LibreOffice],
            "and what draws a sheet is the render engine"
        );
    }

    // Binary DXF (`AutoCAD Binary DXF` sentinel) fails `ascii_dxf` -> `Libre` whatever it holds.
    let binary = written(
        "a-binary-face.dxf",
        "AutoCAD Binary DXF\r\n\u{1a}\u{0}0\u{0}3\u{0}D\u{0}F\u{0}A\u{0}C\u{0}E\u{0}",
    );
    assert_eq!(
        kind_of_with_facts(&binary, &config, None),
        Some(PreviewType::Libre),
        "a drawing written as binary is the render engine's"
    );

    // Whole route: the `dxf` signature names `dxf` and the file's own extension agrees, so
    // `src/formats/content_type/probe.rs::classify` returns `Content::Unknown` (name decides)
    // and `route.named` stays `Models`. If content answered `Kind(Libre)`, `drawn_by_of` would
    // hand a 3D mesh to LibreOffice instead of f3d.
    let mesh = folder.join("a-face.dxf");
    let probe = crate::formats::content_type::Probe::read(&mesh);
    let route = resolve(&mesh, &config, &probe);
    assert_eq!(
        route.content,
        crate::formats::content_type::Content::Unknown,
        "a drawing under its own name is the router's to settle"
    );
    assert_eq!(route.named, Some(PreviewType::Models));

    // Machine half: `AppConfig::default()` has no chosen viewer, so result follows
    // `f3d_render::available()` (`Models` if installed, else `Libre`).
    let mesh = folder.join("a-face.dxf");
    assert_eq!(
        kind_of_with_facts(&mesh, &AppConfig::default(), None),
        if f3d_render::available() {
            Some(PreviewType::Models)
        } else {
            Some(PreviewType::Libre)
        },
        "a drawing of a mesh is the viewer's where one is installed and the sheet's where none is"
    );

    // Two overrides that keep `.dxf` `Libre` even with the fake viewer: `3D` gate off
    // (`f3d_preview_enabled = false` -> `claim_libre`'s `the_viewers` false) and `[f3d]` no
    // longer naming the file (`f3d_extensions = []`).
    for closed in [
        AppConfig {
            f3d_preview_enabled: false,
            ..config.clone()
        },
        AppConfig {
            f3d_extensions: Vec::new(),
            ..config.clone()
        },
    ] {
        assert_eq!(
            kind_of_with_facts(&mesh, &closed, None),
            Some(PreviewType::Libre),
            "a drawing the viewer will not be asked to draw is the sheet's"
        );
    }

    // `Asked::Name`: `claim_libre` returns `Libre` without touching the body; this is the
    // `kind_of_content_name` form `content_type` asks.
    assert_eq!(
        kind_of_name(&mesh, &config),
        Some(PreviewType::Libre),
        "a name with no file read behind it is the render engine's"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `readers_for` is a subsequence of `chain(kind)`: same order, only unavailable/refused
/// readers dropped; first asked reader for a document equals the first declared one.
#[test]
fn the_readers_a_file_is_asked_of_are_its_chain_narrowed() {
    for (name, kind) in [
        ("letter.docx", PreviewType::Document),
        ("help.chm", PreviewType::Peazip),
        ("book.epub", PreviewType::Calibre),
        ("drawing.cdr", PreviewType::Libre),
        ("picture.xcf", PreviewType::Magick),
        ("photo.jpg", PreviewType::Images),
        ("shot.nef", PreviewType::Images),
        ("film.mp4", PreviewType::Videos),
        ("notes.txt", PreviewType::Text),
    ] {
        let path = Path::new(name);
        let asked = readers_for(kind, path, &crate::config::config::AppConfig::default());
        let declared = chain(kind);

        assert!(
            asked.len() <= declared.len(),
            "`{name}` cannot be asked of more readers than {kind:?} declares"
        );

        // Subsequence check (not set): order must match `chain`, duplicates impossible.
        let mut rest = declared.iter();
        for reader in &asked {
            assert!(
                rest.any(|declared| declared == reader),
                "`{name}` is asked of {reader:?} out of the order {kind:?} declares"
            );
        }
    }

    assert_eq!(
        readers_for(
            PreviewType::Document,
            Path::new("letter.docx"),
            &crate::config::config::AppConfig::default(),
        )
        .first(),
        chain(PreviewType::Document).first(),
        "the first reader of a chain that can answer is the one asked"
    );
}

/// `readers_for` answers under a held `CONFIG` lock instead of re-locking it (deadlock).
///
/// INVARIANT: the render-engine reader (`Reader::LibreOffice`) and model reader (`Reader::F3d`)
/// inside `readers_for` use `*_available_in(config)`/`refused_in`, never `available()`/
/// `program()` which lock `CONFIG` again on the same thread (non-reentrant mutex); other
/// readers' `available()` helpers read process caches, not `CONFIG`
/// (`src/formats/routing/readers.rs::can_answer`). Production callers now snapshot `CONFIG` and
/// drop the guard before routing (`src/ui/preview_window/engine_render.rs::request_engine_render`
/// clones it before `kind_of`/`readers_for`; `src/ui/preview_window/pin_walk.rs::ask_the_planner`
/// snapshots it for `answer_pin_job`'s `pin_navigation::list_for` walk), so this test itself holds
/// the guard as the defensive check of the no-re-lock invariant. Worker thread + 10 s
/// `recv_timeout` turns a deadlock into a failed test.
/// Same defect pinned for the engine chain in
/// `src/formats/office_formats.rs::asking_for_an_engine_under_the_held_lock_answers_rather_than_deadlocks`.
#[test]
fn narrowing_a_chain_under_the_held_lock_answers_rather_than_deadlocks() {
    let config = AppConfig::default();
    let asked: Vec<(PreviewType, Vec<Reader>)> = [
        (PreviewType::Document, "letter.docx"),
        (PreviewType::Models, "scene.stl"),
    ]
    .iter()
    .map(|(kind, name)| (*kind, readers_for(*kind, Path::new(name), &config)))
    .collect();

    let _held = crate::CONFIG
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let (answered, answer) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        let _ = answered.send(
            [
                (PreviewType::Document, "letter.docx"),
                (PreviewType::Models, "scene.stl"),
            ]
            .iter()
            .map(|(kind, name)| (*kind, readers_for(*kind, Path::new(name), &config)))
            .collect::<Vec<_>>(),
        );
    });

    let answer = answer
        .recv_timeout(std::time::Duration::from_secs(10))
        .expect("narrowing a chain answers under the held lock, rather than deadlocking on it");
    assert_eq!(
        answer, asked,
        "and it answers what the same question answers unlocked"
    );
}

/// The two video entry points for `ts`/`mts`: `kind_of_name` (`Asked::Name`) claims by list
/// membership -> `Videos`; `kind_of` (`Asked::File`) reads the bytes -> `Text` for a
/// nonexistent/non-MPEG-TS file.
#[test]
fn a_name_the_content_answered_with_is_asked_of_the_lists_alone() {
    let config = AppConfig::default();
    let stream = Path::new("content.ts");

    assert_eq!(
        kind_of_name(stream, &config),
        Some(PreviewType::Videos),
        "a signature that named a transport stream has already settled what it is"
    );
    assert_eq!(
        kind_of(stream, &config),
        Some(PreviewType::Text),
        "and a file of that name which is not one is the source the text lists claim"
    );
}

/// `nav_category` folds every `PreviewType` into its pin-navigation category
/// (`src/formats/routing.rs::nav_category`): engine halves fold into their base kind's group.
#[test]
fn a_kind_folds_into_the_thing_a_user_would_call_it() {
    for (kind, expected) in [
        (PreviewType::Images, NavCategory::Images),
        (PreviewType::Magick, NavCategory::Images),
        (PreviewType::Videos, NavCategory::Video),
        (PreviewType::Audio, NavCategory::Audio),
        (PreviewType::Ebook, NavCategory::Documents),
        (PreviewType::Calibre, NavCategory::Documents),
        (PreviewType::Document, NavCategory::Documents),
        (PreviewType::Libre, NavCategory::Documents),
        (PreviewType::Archives, NavCategory::Archives),
        (PreviewType::Peazip, NavCategory::Archives),
        (PreviewType::Text, NavCategory::Text),
        (PreviewType::Fonts, NavCategory::Fonts),
        (PreviewType::Design, NavCategory::Design),
        (PreviewType::Vector, NavCategory::Design),
        (PreviewType::Models, NavCategory::Design),
    ] {
        assert_eq!(nav_category(kind), expected, "{kind:?} is a {expected:?}");
    }
}

/// Kinds sharing a tray switch (`PreviewType::enabled_in`/`set_enabled_in`) are one
/// `nav_category`, so `PinNavFileTypes::Category` walks never split a switch group.
#[test]
fn the_kinds_that_share_a_switch_share_a_category() {
    let config = AppConfig::default();
    let kinds = [
        PreviewType::Images,
        PreviewType::Magick,
        PreviewType::Videos,
        PreviewType::Audio,
        PreviewType::Ebook,
        PreviewType::Calibre,
        PreviewType::Document,
        PreviewType::Libre,
        PreviewType::Archives,
        PreviewType::Peazip,
        PreviewType::Text,
        PreviewType::Fonts,
        PreviewType::Design,
        PreviewType::Vector,
        PreviewType::Models,
    ];

    // Clear all 11 gate fields, then turn one kind's switch back on via `set_enabled_in` (engine
    // halves flip their base kind's field): every other kind now enabled shares that switch.
    for kind in kinds {
        let mut probe = config.clone();
        probe.image_preview_enabled = false;
        probe.video_preview_enabled = false;
        probe.audio_preview_enabled = false;
        probe.text_preview_enabled = false;
        probe.ebook_preview_enabled = false;
        probe.archive_preview_enabled = false;
        probe.document_preview_enabled = false;
        probe.font_preview_enabled = false;
        probe.design_preview_enabled = false;
        probe.vector_preview_enabled = false;
        probe.f3d_preview_enabled = false;
        kind.set_enabled_in(&mut probe, true);

        let switched = kind.enabled_in(&probe);
        assert!(
            switched,
            "{kind:?} is switched back on by the switch it is written for"
        );

        // INVARIANT: every kind brought up by this switch has the same `nav_category`; a
        // switch turning on another category would leak files into a filtered walk the user
        // turned off.
        for other in kinds {
            if other.enabled_in(&probe) {
                assert_eq!(
                    nav_category(other),
                    nav_category(kind),
                    "{other:?} is switched by {kind:?}'s gate, and so has to be walked with it"
                );
            }
        }
    }
}

/// `chain` declarations: `Document = [Office, LibreOffice]`, `Images = [Native, ImageMagick]`,
/// `Magick = [ImageMagick]`; `.cdr` routes to `Libre` (1 reader) and `.chm` to `Peazip`
/// (1 reader, immediate listing; Calibre's page costs seconds — see
/// `DEFAULT_PEAZIP_EXTENSIONS` history in `src/formats/lists/built_ins.rs`).
#[test]
fn the_chain_names_the_readers_of_each_kind() {
    let config = AppConfig::default();

    assert_eq!(
        chain(PreviewType::Document),
        &[Reader::Office, Reader::LibreOffice],
        "a document is the application's to draw where it is installed, and the engine's where it is not"
    );
    assert_eq!(
        chain(PreviewType::Images),
        &[Reader::Native, Reader::ImageMagick],
        "a picture is the readers of this app first, and the image converter behind them for the \
         codec package the machine has not been given"
    );
    assert_eq!(
        chain(PreviewType::Magick),
        &[Reader::ImageMagick],
        "and a name of the engine's own has no reader in front of it: nothing here opens one"
    );

    for (name, kind) in [
        ("drawing.cdr", PreviewType::Libre),
        ("help.chm", PreviewType::Peazip),
    ] {
        let reached = kind_of(Path::new(name), &config);
        assert_eq!(reached, Some(kind), "`{name}` is the {kind:?} kind's");
        assert_eq!(
            chain(kind).len(),
            1,
            "`{name}` has the one reader it has always had: what it gives up is deliberate"
        );
    }
}

/// `Audio`: by `[audio]` name, or by the `audio_formats::remember_audio_only` verdict for a
/// video-named container whose streams hold sound and no picture (`claim_video` declines it,
/// `claim_audio` accepts it; both `kind_of` and `kind_of_name` see the verdict).
#[test]
fn a_sound_is_the_name_it_carries_or_the_streams_a_probe_found() {
    let config = AppConfig::default();

    for name in [
        "track.flac",
        "song.mp3",
        "book.m4b",
        "radio.mka",
        "album.opus",
    ] {
        assert_eq!(
            kind_of(Path::new(name), &config),
            Some(PreviewType::Audio),
            "`{name}` is a sound"
        );
    }

    assert_eq!(
        chain(PreviewType::Audio),
        &[Reader::Native, Reader::Ffmpeg],
        "a sound is played inside this app's own process before FFmpeg's player is asked"
    );

    // `remember_audio_only` keys on `head::Key` (path + mtime + len), not extension, and the
    // map is global with no per-test cleanup: use a path no other test names.
    let probed = Path::new("routing-test-audio-only-container.mkv");
    assert_eq!(
        kind_of(probed, &config),
        Some(PreviewType::Videos),
        "a container of a video's name is a video until a probe says otherwise"
    );

    crate::formats::audio_formats::remember_audio_only(probed);
    assert_eq!(
        kind_of(probed, &config),
        Some(PreviewType::Audio),
        "and a sound once its own streams have answered for it"
    );
    assert_eq!(
        kind_of_name(probed, &config),
        Some(PreviewType::Audio),
        "the same answer through the name half of the question, which is the form the \
         content tier asks in"
    );
}

/// `resolve`'s fields equal the standalone questions for every shipped list path:
/// `route.named == kind_of`, `route.drawing == drawing_of`, `route.page == page_of` for
/// `Ebook` (else `Comic`), and `route.drawn_by == DrawnBy::Nothing` iff `route.named` is one
/// of the five engine-drawn kinds (`Document|Libre|Calibre|Magick|Models`; see [`DrawnBy`]).
///
/// Pins the record against the per-module answers it replaced; the shipped loop exercises
/// `Probe::read` on absent paths (`Content::Unknown`, name lists decide).
#[test]
fn a_route_says_what_the_four_questions_it_is_made_of_say() {
    let config = AppConfig {
        text_dont_preview_secrets: false,
        ..Default::default()
    };

    for (kind, paths) in shipped_lists(&config) {
        for path in paths {
            let probe = crate::formats::content_type::Probe::read(&path);
            let route = resolve(&path, &config, &probe);

            assert_eq!(
                route.named,
                kind_of(&path, &config),
                "`{}` is reached as one kind here and another by the router",
                path.display()
            );
            assert_eq!(
                route.drawing,
                drawing_of(&path),
                "`{}` is one half of the drawing kind here and another by the name",
                path.display()
            );

            if route.named == Some(PreviewType::Ebook) {
                assert_eq!(
                    route.page,
                    page_of(&path, &config, probe.facts()),
                    "`{}` is one half of the book kind here and another by the list",
                    path.display()
                );
            } else {
                assert_eq!(
                    route.page,
                    Page::Comic,
                    "`{}` is not a book, so which half of one it is has no answer to be \
                     wrong about",
                    path.display()
                );
            }

            // Engine-drawn kinds map to `DrawnBy::Nothing` in `drawn_by_of`: the four engine
            // halves (`Document`/`Libre`/`Calibre`/`Magick`) plus `Models` (sole reader `F3d`).
            // Every other claimed kind has a reader or renderer here.
            let engine_kind = matches!(
                route.named,
                Some(PreviewType::Document)
                    | Some(PreviewType::Libre)
                    | Some(PreviewType::Calibre)
                    | Some(PreviewType::Magick)
                    | Some(PreviewType::Models)
            );

            assert_eq!(
                route.drawn_by == DrawnBy::Nothing,
                engine_kind,
                "`{}` is the {kind:?} list's, and its reader is {}",
                path.display(),
                if engine_kind {
                    "an engine's own window rather than a reader of this app's"
                } else {
                    "a reader of this app's own"
                }
            );
        }
    }
}

/// A custom preset claims only when `exe_path()` resolves: `custom_preset_for` (name only)
/// still finds it, `is_custom_preview` and `custom_preset_that_draws` return false/`None`
/// until the resolver yields a path. Same rule as
/// `src/ui/preview_window/custom_preview.rs::{show, open_fully, a_preset_claims}`.
#[test]
fn a_custom_preset_with_an_unresolved_exe_is_not_a_custom_preview() {
    let mut missing = crate::config::config::CustomPreset::named("MissingExe");
    missing.exe = "a program that is not installed.exe".into();
    missing.set_extensions_text("png");
    let path = Path::new("sample.png");
    let config = AppConfig {
        custom_presets: vec![missing],
        custom_preview_enabled: true,
        ..AppConfig::default()
    };

    assert!(custom_preset_for(path, &config).is_some());
    assert!(
        !is_custom_preview(path, &config),
        "a preset whose program does not resolve claims nothing"
    );
    assert!(
        custom_preset_that_draws(path, &config, |_| None).is_none(),
        "and the shared resolved-program rule refuses it too"
    );
    assert!(
        custom_preset_that_draws(path, &config, |exe| Some(exe.to_string())).is_some(),
        "while the same preset claims the file once its program resolves"
    );
}

/// `text_show_extensionless` gates extensionless names for `named_as(Text)` and `kind_of`;
/// `.txt` stays `Text` both ways.
#[test]
fn extensionless_files_route_to_text_when_enabled() {
    let mut config = AppConfig::default();
    let extensionless_path = Path::new("extensionless_sample");
    let txt_path = Path::new("notes.txt");

    assert!(!config.text_show_extensionless);
    assert!(!named_as(extensionless_path, &config, PreviewType::Text));
    assert_eq!(kind_of(extensionless_path, &config), None);
    assert!(named_as(txt_path, &config, PreviewType::Text));
    assert_eq!(kind_of(txt_path, &config), Some(PreviewType::Text));

    config.text_show_extensionless = true;
    assert!(named_as(extensionless_path, &config, PreviewType::Text));
    assert_eq!(
        kind_of(extensionless_path, &config),
        Some(PreviewType::Text)
    );
    assert!(named_as(txt_path, &config, PreviewType::Text));
    assert_eq!(kind_of(txt_path, &config), Some(PreviewType::Text));

    config.text_show_extensionless = false;
    assert!(!named_as(extensionless_path, &config, PreviewType::Text));
    assert_eq!(kind_of(extensionless_path, &config), None);
    assert!(named_as(txt_path, &config, PreviewType::Text));
    assert_eq!(kind_of(txt_path, &config), Some(PreviewType::Text));
}

/// `text_dont_preview_secrets` (default true) hides `.env`/`.env.local` from `Text`; template
/// exemption in `src/formats/secret_files.rs::is_secret_file` keeps `.env.example` previewed.
#[test]
fn secret_files_are_not_previewed_when_enabled_and_previewed_when_disabled() {
    let mut config = AppConfig::default();
    let env_file = Path::new(".env");
    let env_local = Path::new(".env.local");
    let env_example = Path::new(".env.example");

    // Default true: `.env` and `.env.local` blocked.
    assert!(config.text_dont_preview_secrets);
    assert!(!named_as(env_file, &config, PreviewType::Text));
    assert_eq!(kind_of(env_file, &config), None);
    assert!(!named_as(env_local, &config, PreviewType::Text));
    assert_eq!(kind_of(env_local, &config), None);

    // `.env.example`: template suffix exempt in `is_secret_file`.
    assert!(named_as(env_example, &config, PreviewType::Text));
    assert_eq!(kind_of(env_example, &config), Some(PreviewType::Text));

    config.text_dont_preview_secrets = false;
    assert!(named_as(env_file, &config, PreviewType::Text));
    assert_eq!(kind_of(env_file, &config), Some(PreviewType::Text));
    assert!(named_as(env_local, &config, PreviewType::Text));
    assert_eq!(kind_of(env_local, &config), Some(PreviewType::Text));
}

/// `config.excludes` (dotted-tail match via `archive_formats::claims_in`) outranks every list,
/// custom preset and content answer: excluded `.zip` is `None` from `kind_of*`, false from
/// `named_as`/`previewed_as`/`is_custom_preview`, `Content::Foreign` from `content_type::of`.
/// Non-excluded names (`png`, other archives) route unchanged; a dotted `tar.gz` exclusion
/// matches only names ending in it.
#[test]
fn excluded_extensions_outrank_lists_custom_presets_and_content() {
    let zip = Path::new(r"C:\downloads\release.zip");
    let png = Path::new(r"C:\pictures\photo.png");
    assert_eq!(
        kind_of(zip, &AppConfig::default()),
        Some(PreviewType::Archives)
    );

    let mut preset = crate::config::config::CustomPreset::named("ArchiveViewer");
    preset.exe = "cmd.exe".into();
    preset.set_extensions_text("zip");
    let with_preset = AppConfig {
        custom_presets: vec![preset],
        custom_preview_enabled: true,
        ..AppConfig::default()
    };
    assert!(
        custom_preset_for(zip, &with_preset).is_some(),
        "the preset claims the archive name before any exclusion"
    );

    let config = AppConfig {
        excluded_extensions: vec!["zip".into()],
        ..with_preset
    };

    assert_eq!(kind_of(zip, &config), None, "the archive list does not win");
    assert_eq!(kind_of_with_facts(zip, &config, None), None);
    assert_eq!(kind_of_name(zip, &config), None);
    assert!(!named_as(zip, &config, PreviewType::Archives));
    assert!(!previewed_as(zip, &config, PreviewType::Archives));
    assert!(
        custom_preset_for(zip, &config).is_none(),
        "the custom preset does not win either"
    );
    assert!(!is_custom_preview(zip, &config));
    assert!(
        custom_preset_that_draws(zip, &config, |exe| Some(exe.to_string())).is_none(),
        "even with its program resolved, an excluded name has no custom preview"
    );
    assert_eq!(
        crate::formats::content_type::of(zip, &config),
        crate::formats::content_type::Content::Foreign,
        "the content answer is empty for an excluded name"
    );

    assert_eq!(
        kind_of(png, &config),
        Some(PreviewType::Images),
        "a name the exclusion list does not carry still routes"
    );
    assert!(named_as(png, &config, PreviewType::Images));

    // Dotted exclusion entries use `archive_formats::claims_in` (Compound rule), same as
    // `[archive]`: `tar.gz` matches the name tail, not extension `gz` alone.
    let dotted = AppConfig {
        excluded_extensions: vec!["tar.gz".into()],
        ..AppConfig::default()
    };
    assert_eq!(kind_of(Path::new("sources.tar.gz"), &dotted), None);
    assert_eq!(
        kind_of(zip, &dotted),
        Some(PreviewType::Archives),
        "and a dotted entry leaves another archive name alone"
    );
}
