use super::*;

/// `[font] extensions` (`lists::FONT`): `Default` starts at the built-in list; `.OTF,ttf` is
/// normalized to `otf,ttf`; a file with no `[font]` section reads the built-in list and `differs`
/// reports it for rewriting.
#[test]
fn the_font_list_is_written_out_and_read_back() {
    let config = AppConfig::default();
    assert_eq!(
        config.font_extensions,
        crate::formats::text_formats::sanitize_extension_list(lists::DEFAULT_FONT_EXTENSIONS)
    );

    let mut ini = Ini::new();
    ini.set(
        lists::FONT.section,
        "extensions",
        Some(".OTF,ttf".to_string()),
    );

    let config = read_file(&mut ini);
    assert_eq!(config.font_extensions, vec!["otf", "ttf"]);

    // Missing `[font]` section -> built-in list (`List::read`) and `differs` -> true (file to
    // rewrite).
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "run_at_startup", Some("true".to_string()));

    let config = read_file(&mut ini);
    assert_eq!(
        config.font_extensions,
        crate::formats::text_formats::sanitize_extension_list(lists::DEFAULT_FONT_EXTENSIONS)
    );
    assert!(
        config.differs(&ini),
        "and the file, which has no such section, is one to write"
    );
}

/// `PreviewType::Fonts` maps to `font_preview_enabled` alone
/// (`src/config/config/setting_types.rs::PreviewType::enabled_in`); toggling it leaves `Vector` and
/// `Images` unchanged.
#[test]
fn the_fonts_gate_is_a_switch_of_its_own() {
    let mut config = AppConfig::default();
    assert!(PreviewType::Fonts.enabled_in(&config));

    PreviewType::Fonts.set_enabled_in(&mut config, false);
    assert!(!PreviewType::Fonts.enabled_in(&config));
    assert!(PreviewType::Vector.enabled_in(&config));
    assert!(PreviewType::Images.enabled_in(&config));

    PreviewType::Fonts.set_enabled_in(&mut config, true);
    assert!(PreviewType::Fonts.enabled_in(&config));
}

/// `[magick] extensions` (`lists::MAGICK`): own section, normalized on read (`.NEF, cr3` ->
/// `nef,cr3`), built-in list on missing section with `differs` true. `PreviewType::Magick` has no
/// gate of its own: it shares `image_preview_enabled` with `Images`.
///
/// No Magick-only cache budget or idle setting: developed frames keep the shared image cache
/// (`image_cache_mb`), and the PNG page is kept in the document cache image folder under
/// `image_disk_cache_mb` (`src/engines/imagemagick_render.rs`, `src/engines/document_cache.rs`).
#[test]
fn the_pictures_the_magick_engine_is_asked_about_are_a_list_and_a_gate_of_their_own() {
    let config = AppConfig::default();
    assert_eq!(
        config.magick_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_MAGICK_EXTENSIONS)
    );

    let mut ini = Ini::new();
    ini.set(
        lists::MAGICK.section,
        "extensions",
        Some(".NEF, cr3".to_string()),
    );

    let config = read_file(&mut ini);
    assert_eq!(config.magick_extensions, vec!["nef", "cr3"]);

    // Missing `[magick]` section -> built-in list + `differs` true.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "run_at_startup", Some("true".to_string()));

    let config = read_file(&mut ini);
    assert_eq!(
        config.magick_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_MAGICK_EXTENSIONS)
    );
    assert!(
        config.differs(&ini),
        "and the file, which has no such section, is one to write"
    );

    // `MAGICK_EXTENSIONS_BEFORE_THE_REST` -> `DEFAULT_MAGICK_EXTENSIONS` via `repair_older_lists`,
    // giving existing installs the added names (`sun`, `pict`, `rgb`, `ase`, `fax`, ...).
    let mut ini = Ini::new();
    ini.set(
        lists::MAGICK.section,
        "extensions",
        Some(lists::MAGICK_EXTENSIONS_BEFORE_THE_REST.to_string()),
    );

    let config = read_file(&mut ini);
    assert_eq!(
        config.magick_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_MAGICK_EXTENSIONS)
    );
    for name in ["sun", "pict", "rgb", "ase", "fax"] {
        assert!(
            config.magick_extensions.iter().any(|entry| entry == name),
            "`{name}` is one of the names added since"
        );
    }

    // `Magick` toggles through `Images` (`image_preview_enabled`) only; the list is untouched.
    let mut config = AppConfig::default();
    assert!(PreviewType::Magick.enabled_in(&config));

    PreviewType::Magick.set_enabled_in(&mut config, false);
    assert!(!PreviewType::Magick.enabled_in(&config));
    assert!(!PreviewType::Images.enabled_in(&config));
    assert!(PreviewType::Libre.enabled_in(&config));
    assert_eq!(
        config.magick_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_MAGICK_EXTENSIONS)
    );

    PreviewType::Images.set_enabled_in(&mut config, true);
    assert!(PreviewType::Magick.enabled_in(&config));
}

/// `[calibre] extensions` (`lists::CALIBRE`): own section, normalized on read (`.MOBI, epub` ->
/// `mobi,epub`), built-in list on missing section with `differs` true. `PreviewType::Calibre`
/// shares the `Ebook` gate (`ebook_preview_enabled`).
///
/// No Calibre TTL or cache setting: `ebook-convert` is one-shot (runs per conversion and exits),
/// so there is no kept-alive process to bound (`src/engines/calibre_render.rs`); converted pages
/// live in the document cache under `document_cache_mb` (`src/engines/document_cache.rs`).
#[test]
fn the_books_the_calibre_engine_is_asked_about_are_a_list_and_a_gate_of_their_own() {
    let config = AppConfig::default();
    assert_eq!(
        config.calibre_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_CALIBRE_EXTENSIONS)
    );

    let mut ini = Ini::new();
    ini.set(
        lists::CALIBRE.section,
        "extensions",
        Some(".MOBI, epub".to_string()),
    );

    let config = read_file(&mut ini);
    assert_eq!(config.calibre_extensions, vec!["mobi", "epub"]);

    // Missing `[calibre]` section -> built-in list + `differs` true.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "run_at_startup", Some("true".to_string()));

    let config = read_file(&mut ini);
    assert_eq!(
        config.calibre_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_CALIBRE_EXTENSIONS)
    );
    assert!(
        config.differs(&ini),
        "and the file, which has no such section, is one to write"
    );

    // Gate is separate from the list: toggling `Calibre`/`Ebook` leaves `calibre_extensions`
    // unchanged, so switching back on restores the configured list.
    let mut config = AppConfig::default();
    PreviewType::Calibre.set_enabled_in(&mut config, false);
    assert!(!PreviewType::Ebook.enabled_in(&config));
    assert_eq!(
        config.calibre_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_CALIBRE_EXTENSIONS)
    );

    PreviewType::Ebook.set_enabled_in(&mut config, true);
    assert!(PreviewType::Calibre.enabled_in(&config));
}

/// Engine-drawn `PreviewType` pairs share one gate
/// (`src/config/config/setting_types.rs::PreviewType::enabled_in`): `Libre` <-> `Document`,
/// `Peazip` <-> `Archives`, `Magick` <-> `Images`, `Calibre` <-> `Ebook`. Setting either side moves
/// the other.
#[test]
fn an_engine_drawn_kind_is_switched_by_the_kind_it_belongs_to() {
    let mut config = AppConfig::default();

    for (kind, gate) in [
        (PreviewType::Libre, PreviewType::Document),
        (PreviewType::Peazip, PreviewType::Archives),
        (PreviewType::Magick, PreviewType::Images),
        (PreviewType::Calibre, PreviewType::Ebook),
    ] {
        kind.set_enabled_in(&mut config, false);

        assert!(!kind.enabled_in(&config));
        assert!(
            !gate.enabled_in(&config),
            "the gate the kind belongs to came down with it"
        );

        gate.set_enabled_in(&mut config, true);

        assert!(kind.enabled_in(&config), "and back up with it");
        assert!(gate.enabled_in(&config));
    }
}

/// `[f3d]` repair: `F3D_EXTENSIONS_BEFORE_DXF` is replaced with `DEFAULT_F3D_EXTENSIONS` (adds
/// `dxf`) by `src/formats/lists/list_store.rs::repair_older_lists`. An edited list
/// (`gly,<before>`) matches neither snapshot and is kept verbatim.
/// GOTCHA: the repair matches by entry set only — a current list with `dxf` removed equals the
/// before snapshot and gets `dxf` back; the trade-off is documented on `repair_older_lists`.
#[test]
fn a_model_list_from_before_the_drawing_was_added_to_it_takes_the_name() {
    let mut ini = Ini::new();
    ini.set(
        lists::F3D.section,
        "extensions",
        Some(lists::F3D_EXTENSIONS_BEFORE_DXF.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.f3d_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_F3D_EXTENSIONS),
        "the list this app shipped before the drawing was in it is the list it ships now"
    );
    assert!(
        config.f3d_extensions.contains(&"dxf".to_string()),
        "and the drawing is the entry that list gained"
    );

    let edited = format!("gly,{}", lists::F3D_EXTENSIONS_BEFORE_DXF);
    let mut ini = Ini::new();
    ini.set(lists::F3D.section, "extensions", Some(edited.clone()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.f3d_extensions,
        lists::sanitize_extension_list(&edited),
        "an edit is read as the edit it is"
    );
    assert!(
        !config.f3d_extensions.contains(&"dxf".to_string()),
        "and a drawing somebody took out of their own list is not put back into it"
    );
}

/// `[f3d] extensions` (`lists::F3D`): own section, normalized on read (`.STL,obj` -> `stl,obj`),
/// built-in list on missing section with `differs` true. `PreviewType::Models` has its own gate
/// (`f3d_preview_enabled`), not paired with another kind; without an installed f3d there is no
/// model preview (`src/formats/f3d_render.rs::available_in`, `src/formats/routing/readers.rs`).
#[test]
fn the_models_the_f3d_engine_is_asked_about_are_a_list_and_a_gate_of_their_own() {
    let config = AppConfig::default();
    assert_eq!(
        config.f3d_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_F3D_EXTENSIONS)
    );

    let mut ini = Ini::new();
    ini.set(
        lists::F3D.section,
        "extensions",
        Some(".STL,obj".to_string()),
    );

    let config = read_file(&mut ini);
    assert_eq!(config.f3d_extensions, vec!["stl", "obj"]);

    // Missing `[f3d]` section -> built-in list + `differs` true.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "run_at_startup", Some("true".to_string()));

    let config = read_file(&mut ini);
    assert_eq!(
        config.f3d_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_F3D_EXTENSIONS)
    );
    assert!(
        config.differs(&ini),
        "and the file, which has no such section, is one to write"
    );

    // Gate only: switching `Models` off leaves the list and every other kind's gate unchanged.
    let mut config = AppConfig::default();
    PreviewType::Models.set_enabled_in(&mut config, false);
    assert!(!PreviewType::Models.enabled_in(&config));
    for other in [
        PreviewType::Images,
        PreviewType::Vector,
        PreviewType::Design,
        PreviewType::Document,
    ] {
        assert!(
            other.enabled_in(&config),
            "{other:?} came down with the models"
        );
    }
    assert_eq!(
        config.f3d_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_F3D_EXTENSIONS)
    );

    PreviewType::Models.set_enabled_in(&mut config, true);
    assert!(PreviewType::Models.enabled_in(&config));
}

/// `render_html` (`DEFAULT_RENDER_HTML == false`): `.htm` / `.html` preview as text until the
/// file or the tray's `Render HTML` row sets `true` (WebView2 page,
/// `src/config/config/defaults.rs::DEFAULT_RENDER_HTML`). Absent key keeps the default, so files
/// written before the key existed read as text.
#[test]
fn a_page_of_html_is_markup_until_the_tray_says_otherwise() {
    assert_eq!(AppConfig::default().render_html, DEFAULT_RENDER_HTML);

    // Absent key -> default `false`; `to_ini`/`ordered_text` write `render_html=false` under
    // the `Text Preview` heading on the next save.
    let mut ini = Ini::new();
    let config = read_file(&mut ini);
    assert!(!config.render_html);

    let written = ordered_text(&config.to_ini());
    assert!(
        written.contains("render_html=false"),
        "the key is written under the heading the table names it in:\n{written}"
    );

    // Round-trip: `ordered_text(to_ini)` writes `render_html` and `apply_ini` reads it back.
    for setting in [true, false] {
        let config = AppConfig {
            render_html: setting,
            ..Default::default()
        };

        let written = ordered_text(&config.to_ini());
        let mut read_back = Ini::new();
        read_back
            .read(written)
            .expect("a file this app wrote is one it can read");

        let mut config = AppConfig::default();
        config.apply_ini(&read_back);
        assert_eq!(
            config.render_html, setting,
            "`render_html={setting}` read back"
        );
    }
}

/// `[image]` repair: `IMAGE_EXTENSIONS_BEFORE_SVG` is replaced with `DEFAULT_IMAGE_EXTENSIONS`
/// (`repair_older_lists`); an app-authored older list gains the entries added since, which would
/// otherwise reach fresh installs only.
#[test]
fn a_list_holding_the_apps_own_older_image_entries_takes_the_ones_added_to_it() {
    let mut ini = Ini::new();
    ini.set(
        lists::IMAGE.section,
        "extensions",
        Some(lists::IMAGE_EXTENSIONS_BEFORE_SVG.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.image_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_IMAGE_EXTENSIONS),
        "the list the app shipped before is read as the list it ships now"
    );
}

/// `[video]` / `[ffmpeg]` split: `VIDEO_EXTENSIONS_BEFORE_THE_SPLIT` under `[video]` is repaired
/// to `DEFAULT_VIDEO_EXTENSIONS`; the absent `[ffmpeg]` section reads `DEFAULT_FFMPEG_EXTENSIONS`;
/// `differs` is true. Two lists: Windows codecs (`[video]`) and FFmpeg-only (`[ffmpeg]`).
#[test]
fn a_video_list_from_before_the_split_is_read_as_the_two_lists_of_now() {
    let mut ini = written_file_before_this_build(&[lists::FFMPEG.section]);
    ini.set(
        lists::VIDEO.section,
        "extensions",
        Some(lists::VIDEO_EXTENSIONS_BEFORE_THE_SPLIT.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.video_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_VIDEO_EXTENSIONS),
        "the engine is asked about the names it can read"
    );
    assert_eq!(
        config.ffmpeg_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_FFMPEG_EXTENSIONS),
        "and the rest of the old list is the player's"
    );
    assert!(
        config.differs(&ini),
        "a file written before the split is one to write again"
    );
}

/// Edited `[video]` list (`<before-split>,film-of-mine`) matches no shipped snapshot, so it is
/// kept verbatim; the absent `[ffmpeg]` section still reads `DEFAULT_FFMPEG_EXTENSIONS`.
#[test]
fn a_video_list_of_the_users_own_is_left_as_it_is() {
    let mut ini = written_file_before_this_build(&[lists::FFMPEG.section]);
    let edited = format!("{},film-of-mine", lists::VIDEO_EXTENSIONS_BEFORE_THE_SPLIT);
    ini.set(lists::VIDEO.section, "extensions", Some(edited.clone()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.video_extensions,
        lists::sanitize_extension_list(&edited),
        "an edit is read as the edit it is"
    );
    assert_eq!(
        config.ffmpeg_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_FFMPEG_EXTENSIONS),
        "and the player's list is the one this build writes"
    );
}

/// `[image]` repair: `IMAGE_EXTENSIONS_BEFORE_THE_WIC_SPELLINGS` -> `DEFAULT_IMAGE_EXTENSIONS`,
/// adding WIC codec spellings (`dib`, `exif`, `heics`, `heifs`, `avcs`, `avifs`, `hif`, `icon`,
/// `jxr`, `wdp`), camera raws (`nef`, `cr3`, `dng`, `raw`, ...), `cur` and `rle`.
/// The same snapshot with one extra entry (`mypic,<before>`) is user-edited and kept verbatim.
#[test]
fn a_list_holding_the_apps_own_pictures_takes_the_codecs_added_to_them() {
    let mut ini = Ini::new();
    ini.set(
        lists::IMAGE.section,
        "extensions",
        Some(lists::IMAGE_EXTENSIONS_BEFORE_THE_WIC_SPELLINGS.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.image_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_IMAGE_EXTENSIONS),
        "the list the app shipped before is read as the list it ships now"
    );
    for name in [
        "dib", "exif", "heics", "heifs", "avcs", "avifs", "hif", "icon", "jxr", "wdp", "nef",
        "cr3", "dng", "raw", "cur", "rle",
    ] {
        assert!(
            config.image_extensions.iter().any(|entry| entry == name),
            "`{name}` is one of the names added since"
        );
    }

    // The same list with one entry of the user's own in it is the user's, and is kept.
    let written = format!("mypic,{}", lists::IMAGE_EXTENSIONS_BEFORE_THE_WIC_SPELLINGS);
    let mut ini = Ini::new();
    ini.set(lists::IMAGE.section, "extensions", Some(written.clone()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.image_extensions,
        lists::sanitize_extension_list(&written),
        "an edit is read as the edit it is"
    );
    assert!(
        !config.image_extensions.contains(&"nef".to_string()),
        "and the names added since are not put into it"
    );
}

/// `[magick]` repair: `MAGICK_EXTENSIONS_BEFORE_THE_NATIVE_MOVES` -> `DEFAULT_MAGICK_EXTENSIONS`,
/// removing native-moved names (`nef`, `cr3`, `dng`, `raw`, `cur`, `rle`, `3fr`, `x3f`, ...) while
/// engine-only names (`xcf`, ...) stay; an edited list (`mycam,<before>`) is kept verbatim.
#[test]
fn a_list_holding_the_apps_own_engine_pictures_loses_the_names_the_codecs_took() {
    let mut ini = Ini::new();
    ini.set(
        lists::MAGICK.section,
        "extensions",
        Some(lists::MAGICK_EXTENSIONS_BEFORE_THE_NATIVE_MOVES.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.magick_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_MAGICK_EXTENSIONS),
        "the list the app shipped before is read as the list it ships now"
    );
    for name in ["nef", "cr3", "dng", "raw", "cur", "rle", "3fr", "x3f"] {
        assert!(
            !config.magick_extensions.iter().any(|entry| entry == name),
            "`{name}` is a picture the readers of this app are asked about first"
        );
    }
    assert!(
        config.magick_extensions.iter().any(|entry| entry == "xcf"),
        "and the names nothing else opens are still the engine's"
    );

    // The same list with one entry of the user's own in it is the user's, and is kept.
    let written = format!("mycam,{}", lists::MAGICK_EXTENSIONS_BEFORE_THE_NATIVE_MOVES);
    let mut ini = Ini::new();
    ini.set(lists::MAGICK.section, "extensions", Some(written.clone()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.magick_extensions,
        lists::sanitize_extension_list(&written),
        "an edit is read as the edit it is"
    );
}

/// `[peazip]` repair: `PEAZIP_EXTENSIONS_BEFORE_THE_BACKENDS` -> `DEFAULT_PEAZIP_EXTENSIONS`,
/// adding backend names (`arc`, `zpaq`, `br`, `bcm`, `lpaq8`, ...).
#[test]
fn a_list_holding_the_apps_own_peazip_entries_takes_the_backends_added_to_them() {
    let mut ini = Ini::new();
    ini.set(
        lists::PEAZIP.section,
        "extensions",
        Some(lists::PEAZIP_EXTENSIONS_BEFORE_THE_BACKENDS.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.peazip_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_PEAZIP_EXTENSIONS),
        "the list the app shipped before is read as the list it ships now"
    );
    for name in ["arc", "zpaq", "br", "bcm", "lpaq8"] {
        assert!(
            config.peazip_extensions.iter().any(|entry| entry == name),
            "`{name}` is one of the names added with the backends"
        );
    }
}

/// Cross-list moves: `cbz` moved `[archive]` -> `[ebook]` (`ARCHIVE_EXTENSIONS_BEFORE_THE_COMICS`),
/// `lit` moved `[peazip]` -> `[calibre]` (`PEAZIP_EXTENSIONS_BEFORE_THE_EBOOKS`), `chm` was both and
/// is back in `[peazip]` / out of `[calibre]` (`PEAZIP_EXTENSIONS_BEFORE_THE_HELP_FILE`,
/// `CALIBRE_EXTENSIONS_WITH_THE_HELP_FILE`). Shipped snapshots are repaired to the current
/// defaults; the absent `[ebook]` section reads `DEFAULT_EBOOK_EXTENSIONS` (`cbz` included) and
/// `differs` is true.
#[test]
fn a_list_holding_the_apps_own_entries_loses_the_names_that_became_books() {
    let mut ini = Ini::new();
    ini.set(
        lists::ARCHIVE.section,
        "extensions",
        Some(lists::ARCHIVE_EXTENSIONS_BEFORE_THE_COMICS.to_string()),
    );
    ini.set(
        lists::PEAZIP.section,
        "extensions",
        Some(lists::PEAZIP_EXTENSIONS_BEFORE_THE_HELP_FILE.to_string()),
    );
    ini.set(
        lists::CALIBRE.section,
        "extensions",
        Some(lists::CALIBRE_EXTENSIONS_WITH_THE_HELP_FILE.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.archive_extensions,
        crate::formats::text_formats::sanitize_archive_extension_list(
            lists::DEFAULT_ARCHIVE_EXTENSIONS
        ),
        "a comic is not an archive any more"
    );
    assert_eq!(
        config.peazip_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_PEAZIP_EXTENSIONS),
        "and the help file the engine had taken is the archiver's again"
    );
    assert_eq!(
        config.calibre_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_CALIBRE_EXTENSIONS),
        "and the engine's list is without it, with the Microsoft Reader book it kept"
    );

    for name in ["cbz", "lit"] {
        assert!(
            !config.archive_extensions.iter().any(|entry| entry == name)
                && !config.peazip_extensions.iter().any(|entry| entry == name),
            "`{name}` is a book now, so no listing list carries it"
        );
    }

    assert!(
        config.peazip_extensions.iter().any(|entry| entry == "chm"),
        "and the help file the engine had taken for a build is the archiver's again"
    );
    assert!(
        !config.calibre_extensions.iter().any(|entry| entry == "chm"),
        "so a hover on one is a listing rather than a two-second wait"
    );
    assert!(
        config.calibre_extensions.iter().any(|entry| entry == "lit"),
        "and the Microsoft Reader book is the engine's, which is where it stays"
    );

    // Absent `[ebook]` section -> `DEFAULT_EBOOK_EXTENSIONS` (comics included).
    assert_eq!(
        config.ebook_extensions,
        crate::formats::text_formats::sanitize_extension_list(lists::DEFAULT_EBOOK_EXTENSIONS),
        "a file with no `[ebook]` section is given the built-in list"
    );
    assert!(
        config.differs(&ini),
        "and the file, which holds none of that, is one to write"
    );
}

/// `[libre]` repair: `LIBRE_EXTENSIONS_WITH_THE_NAMES_THE_ENGINE_CANNOT_READ` ->
/// `DEFAULT_LIBRE_EXTENSIONS`, dropping names the engine cannot read (`swf`, `epub`, `qxp`,
/// `pm3`, `vssm`, `uof`, ...).
#[test]
fn a_list_holding_the_names_the_engine_cannot_read_loses_them() {
    let mut ini = Ini::new();
    ini.set(
        lists::LIBRE.section,
        "extensions",
        Some(lists::LIBRE_EXTENSIONS_WITH_THE_NAMES_THE_ENGINE_CANNOT_READ.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.libre_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_LIBRE_EXTENSIONS),
        "the list the app shipped before is read as the list it ships now"
    );
    for name in ["swf", "epub", "qxp", "pm3", "vssm", "uof"] {
        assert!(
            !config.libre_extensions.iter().any(|entry| entry == name),
            "`{name}` is one of the names that left it"
        );
    }
}

/// Retired key (`svg_scale`) is neither read nor written: `apply_ini` ignores it, so
/// `vector_scale` stays `DEFAULT_VECTOR_SCALE`; `differs` sees the extra key and rewrites the
/// file without it. No history of old key names survives a save.
#[test]
fn a_name_the_app_no_longer_writes_is_dropped_with_the_line_it_is_on() {
    let mut ini = written_file();
    ini.set(CONFIG_SECTION, "svg_scale", Some("75".to_string()));

    assert!(
        AppConfig::default().differs(&ini),
        "a line the app does not write is one the file is written again for"
    );

    let mut config = AppConfig::default();
    config.apply_ini(&ini);

    assert_eq!(
        config.vector_scale, DEFAULT_VECTOR_SCALE,
        "and the setting it once named is where a fresh installation starts"
    );
}

/// `lists::repair_older_lists` brings old built-in lists (image `BEFORE_DDS`, design `BEFORE_AI`)
/// up to current; retired keys (`off_trigger_key`, `avoid_filename`, `svg_scale`) are not read,
/// so `trigger_key` stays `"alt"`, `avoid_mode` `DEFAULT_AVOID_MODE`, `vector_scale`
/// `DEFAULT_VECTOR_SCALE`; `differs` is true (extra lines dropped on write).
#[test]
fn an_old_file_keeps_its_lists_and_loses_the_names_this_app_no_longer_writes() {
    let mut ini = written_file();
    ini.set(CONFIG_SECTION, "off_trigger_key", Some("ctrl".to_string()));
    ini.set(CONFIG_SECTION, "avoid_filename", Some("true".to_string()));
    ini.set(CONFIG_SECTION, "svg_scale", Some("75".to_string()));
    ini.set(
        lists::IMAGE.section,
        "extensions",
        Some(lists::IMAGE_EXTENSIONS_BEFORE_DDS.to_string()),
    );
    ini.set(
        lists::DESIGN.section,
        "extensions",
        Some(lists::DESIGN_EXTENSIONS_BEFORE_AI.to_string()),
    );

    assert!(
        lists::repair_older_lists(&mut ini),
        "the lists are what the repair has to do with a file like this"
    );

    let mut config = AppConfig::default();
    config.apply_ini(&ini);

    for extension in ["dds", "avif", "heic", "heif", "jxl"] {
        assert!(
            config.image_extensions.contains(&extension.to_string()),
            "`{extension}` is in the list of now"
        );
    }
    assert!(config.design_extensions.contains(&"ai".to_string()));

    assert_eq!(
        config.trigger_key, "alt",
        "a name the app does not write says nothing, however clear it looks"
    );
    assert_eq!(config.avoid_mode, DEFAULT_AVOID_MODE);
    assert_eq!(config.vector_scale, DEFAULT_VECTOR_SCALE);

    assert!(
        config.differs(&ini),
        "and the file, holding lines the app does not write, is one to write again"
    );
}

/// `[design]` repair: both `DESIGN_EXTENSIONS_BEFORE_AI` and
/// `DESIGN_EXTENSIONS_BEFORE_CDR_AND_PROCREATE` -> `DEFAULT_DESIGN_EXTENSIONS` (gains `ai` and
/// `procreate`; `cdr` later moved to `[libre]`, snapshot `DESIGN_EXTENSIONS_WITH_CDR`). Edited
/// `dng,<before-ai>` is kept verbatim.
#[test]
fn a_list_holding_the_apps_own_design_entries_takes_the_ones_added_to_them() {
    for shipped in [
        lists::DESIGN_EXTENSIONS_BEFORE_AI,
        lists::DESIGN_EXTENSIONS_BEFORE_CDR_AND_PROCREATE,
    ] {
        let mut ini = Ini::new();
        ini.set(
            lists::DESIGN.section,
            "extensions",
            Some(shipped.to_string()),
        );

        let config = read_file(&mut ini);

        assert_eq!(
            config.design_extensions,
            lists::sanitize_extension_list(lists::DEFAULT_DESIGN_EXTENSIONS),
            "the list the app shipped before (`{shipped}`) is read as the list it ships now"
        );
    }

    let edited = format!("dng,{}", lists::DESIGN_EXTENSIONS_BEFORE_AI);
    let mut ini = Ini::new();
    ini.set(lists::DESIGN.section, "extensions", Some(edited.clone()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.design_extensions,
        lists::sanitize_extension_list(&edited),
        "a list with an entry of its own is the user's and is kept as written"
    );
}

/// `[image]` repair: `IMAGE_EXTENSIONS_BEFORE_CODEC_FORMATS` -> `DEFAULT_IMAGE_EXTENSIONS`,
/// adding WIC codec formats `avif`, `heic`, `heif`, `jxl`.
#[test]
fn a_list_holding_the_apps_own_image_entries_takes_the_codec_formats_added_to_them() {
    let mut ini = Ini::new();
    ini.set(
        lists::IMAGE.section,
        "extensions",
        Some(lists::IMAGE_EXTENSIONS_BEFORE_CODEC_FORMATS.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.image_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_IMAGE_EXTENSIONS),
        "the list the app shipped before is read as the list it ships now"
    );
    for extension in ["avif", "heic", "heif", "jxl"] {
        assert!(
            config.image_extensions.contains(&extension.to_string()),
            "`{extension}` was added to the built-in list"
        );
    }
}

/// `[image]` repair: `IMAGE_EXTENSIONS_WITH_SVG` -> `DEFAULT_IMAGE_EXTENSIONS`, dropping `svg`
/// and `svgz` (they belong to `[vector]`).
#[test]
fn a_list_holding_the_apps_own_image_entries_gives_the_documents_up() {
    let mut ini = Ini::new();
    ini.set(
        lists::IMAGE.section,
        "extensions",
        Some(lists::IMAGE_EXTENSIONS_WITH_SVG.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.image_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_IMAGE_EXTENSIONS),
        "the list the app shipped before is read as the list it ships now"
    );
    assert!(!config.image_extensions.contains(&"svg".to_string()));
    assert!(!config.image_extensions.contains(&"svgz".to_string()));
}

/// `[vector]` repair: `VECTOR_EXTENSIONS_BEFORE_SVG` -> `DEFAULT_VECTOR_EXTENSIONS`, adding
/// `svg` and `svgz` (the same move that drops them from `[image]`).
#[test]
fn a_list_holding_the_apps_own_vector_entries_takes_the_documents_added_to_them() {
    let mut ini = Ini::new();
    ini.set(
        lists::VECTOR.section,
        "extensions",
        Some(lists::VECTOR_EXTENSIONS_BEFORE_SVG.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.vector_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_VECTOR_EXTENSIONS),
        "the list the app shipped before is read as the list it ships now"
    );
    for extension in ["svg", "svgz"] {
        assert!(
            config.vector_extensions.contains(&extension.to_string()),
            "`{extension}` is a drawing and belongs to the vector list"
        );
    }
}

/// `[vector]` repair: `VECTOR_EXTENSIONS_BEFORE_THE_EPS_SPELLINGS` -> `DEFAULT_VECTOR_EXTENSIONS`,
/// adding `epi`, `epsf`, `ept`, `ept2`, `ept3`.
#[test]
fn a_list_holding_the_apps_own_vector_entries_takes_the_eps_spellings_added_to_them() {
    let mut ini = Ini::new();
    ini.set(
        lists::VECTOR.section,
        "extensions",
        Some(lists::VECTOR_EXTENSIONS_BEFORE_THE_EPS_SPELLINGS.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.vector_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_VECTOR_EXTENSIONS)
    );
    for extension in ["epsf", "epi", "ept", "ept2", "ept3"] {
        assert!(
            config.vector_extensions.contains(&extension.to_string()),
            "`{extension}` is another spelling of the same drawing"
        );
    }
}

/// `[image]` repair: `IMAGE_EXTENSIONS_BEFORE_AVCI` -> `DEFAULT_IMAGE_EXTENSIONS`, adding `avci`.
#[test]
fn a_list_holding_the_apps_own_image_entries_takes_the_avc_still_added_to_them() {
    let mut ini = Ini::new();
    ini.set(
        lists::IMAGE.section,
        "extensions",
        Some(lists::IMAGE_EXTENSIONS_BEFORE_AVCI.to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.image_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_IMAGE_EXTENSIONS)
    );
    assert!(config.image_extensions.contains(&"avci".to_string()));
}

/// Edited list (`dng,<before-svg>`) matches no shipped snapshot and is kept verbatim; entries
/// added since (`svg`, ...) are not injected.
#[test]
fn an_image_list_anyone_has_edited_is_kept_as_written() {
    let written = format!("dng,{}", lists::IMAGE_EXTENSIONS_BEFORE_SVG);

    let mut ini = Ini::new();
    ini.set(lists::IMAGE.section, "extensions", Some(written.clone()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.image_extensions,
        lists::sanitize_extension_list(&written),
        "what the file says is what the list is"
    );
    assert!(!config.image_extensions.contains(&"svg".to_string()));
}
