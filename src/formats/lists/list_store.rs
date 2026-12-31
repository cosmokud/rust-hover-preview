//! Row table for every configured extension/name list: `List`, `LISTS`, and the read, write,
//! reset, and repair operations over them.
//!
//! Each row owns its `Entries` validation rule and its `AppConfig` accessors, so list policy lives
//! in this table rather than per call site; built-in and historical list strings live in
//! `src/formats/lists/built_ins.rs`.

use super::built_ins::{
    ARCHIVE_EXTENSIONS_BEFORE_THE_COMICS, CALIBRE_EXTENSIONS_BEFORE_THE_EBOOKS,
    CALIBRE_EXTENSIONS_WITH_THE_HELP_FILE, DEFAULT_ARCHIVE_EXTENSIONS, DEFAULT_AUDIO_EXTENSIONS,
    DEFAULT_CALIBRE_EXTENSIONS, DEFAULT_DESIGN_EXTENSIONS, DEFAULT_EBOOK_EXTENSIONS,
    DEFAULT_F3D_EXTENSIONS, DEFAULT_FFMPEG_EXTENSIONS, DEFAULT_FONT_EXTENSIONS,
    DEFAULT_IMAGE_EXTENSIONS, DEFAULT_LIBRE_EXTENSIONS, DEFAULT_MAGICK_EXTENSIONS,
    DEFAULT_OFFICE_EXTENSIONS, DEFAULT_PEAZIP_EXTENSIONS, DEFAULT_TEXT_EXTENSIONS,
    DEFAULT_TEXT_NAMES, DEFAULT_VECTOR_EXTENSIONS, DEFAULT_VIDEO_EXTENSIONS,
    DESIGN_EXTENSIONS_BEFORE_AI, DESIGN_EXTENSIONS_BEFORE_CDR_AND_PROCREATE,
    DESIGN_EXTENSIONS_WITH_CDR, F3D_EXTENSIONS_BEFORE_DXF, IMAGE_EXTENSIONS_BEFORE_AVCI,
    IMAGE_EXTENSIONS_BEFORE_CODEC_FORMATS, IMAGE_EXTENSIONS_BEFORE_DDS,
    IMAGE_EXTENSIONS_BEFORE_SVG, IMAGE_EXTENSIONS_BEFORE_THE_WIC_SPELLINGS,
    IMAGE_EXTENSIONS_WITH_SVG, LIBRE_EXTENSIONS_WITH_THE_NAMES_THE_ENGINE_CANNOT_READ,
    MAGICK_EXTENSIONS_BEFORE_THE_NATIVE_MOVES, MAGICK_EXTENSIONS_BEFORE_THE_REST,
    PEAZIP_EXTENSIONS_BEFORE_THE_BACKENDS, PEAZIP_EXTENSIONS_BEFORE_THE_EBOOKS,
    PEAZIP_EXTENSIONS_BEFORE_THE_HELP_FILE, VECTOR_EXTENSIONS_BEFORE_SVG,
    VECTOR_EXTENSIONS_BEFORE_THE_EPS_SPELLINGS, VIDEO_EXTENSIONS_BEFORE_THE_SPLIT,
};
use super::sanitize::Entries;
use crate::config::config::AppConfig;
use configparser::ini::Ini;
use std::path::Path;

/// One configured list row: its `config.ini` location, built-in and historical strings, entry
/// rule, repair flag, and `AppConfig` accessors.
pub(crate) struct List {
    /// `config.ini` section holding the row; `[text]` is shared by `TEXT` (key `extensions`) and
    /// `NAMES` (key `names`), every other row has its own section. WHY separate sections: keeps
    /// long comma lists out of `[settings]` and easy to hand-edit.
    pub(crate) section: &'static str,
    /// Key inside `section`: `extensions` for every row except `NAMES` (`names`).
    pub(crate) key: &'static str,
    /// Raw comma-separated built-in string from `src/formats/lists/built_ins.rs::DEFAULT_*`;
    /// sanitized by `entries` in `List::built_in` and written on first run.
    pub(crate) defaults: &'static str,
    /// Raw strings of older built-in lists this app shipped and later changed.
    /// CONTRACT: each is sanitized through `entries` before comparison in `repair_older_lists`;
    /// empty for rows never changed. Tests also read these snapshots.
    pub(crate) before: &'static [&'static str],
    /// Entry validation rule (`Bare`, `Compound`, `Hashed`, `Name`) used by `built_in`, `read`,
    /// `write`, and each `before` snapshot in `repair_older_lists`.
    pub(crate) entries: Entries,
    /// Whether `repair_older_lists` walks this row.
    ///
    /// Walked: rows with a `before` snapshot, plus `FFMPEG` (new with the `[video]` split and no
    /// older snapshot, but an app-written reorder of its built-in set still equals canonical).
    /// Not walked: `FONT`, `AUDIO`, `OFFICE`, `EBOOK`, `TEXT`, `NAMES` — no build wrote a
    /// different list under them, so any content or order there is the user's and stays untouched.
    /// INVARIANT: non-walked rows keep `before` empty (asserted in
    /// `src/formats/lists/tests.rs::a_section_that_arrived_with_its_kind_is_not_walked`).
    pub(crate) repaired: bool,
    /// Getter for this row's `AppConfig` list field; read by `write_all`, `List::entries`, and
    /// `held` (settings-reset snapshot).
    pub(crate) held: fn(&AppConfig) -> &[String],
    /// Setter for this row's `AppConfig` list field; called by `read_all`, `put`, and
    /// `reset_built_in`.
    ///
    /// WHY two fn pointers (`held` + `set`): `write_all`/`to_ini` need a shared `&AppConfig`,
    /// while `read_all`/resets need `&mut AppConfig`; separate accessors avoid per-row lock/borrow
    /// plumbing.
    pub(crate) set: fn(&mut AppConfig, Vec<String>),
}

impl List {
    /// Built-in list sanitized by `entries`, in canonical lookup/reset form.
    pub(crate) fn built_in(&self) -> Vec<String> {
        self.entries.sanitize(self.defaults)
    }

    /// Current configured list for this row via `held`; read by lookups and `List::claims`.
    pub(crate) fn entries<'a>(&self, config: &'a AppConfig) -> &'a [String] {
        (self.held)(config)
    }

    /// Whether this row's configured list claims `path` (name-only; never opens or probes the file).
    ///
    /// Dispatch by `entries` rule: `Bare`/`Hashed` use
    /// `src/formats/text_formats.rs::matches_configured_extension`; `Name` uses
    /// `matches_configured_name`; `Compound` (`ARCHIVE` only) uses
    /// `src/formats/archive_formats.rs::claims_in`, which matches both the last extension and a
    /// dotted entry's suffix in the lowercased file name (`tar.gz`).
    ///
    /// Not the router: `src/formats/routing.rs::kind_of` asks all rows in order to pick a kind;
    /// content probing is `content_type`'s job.
    pub(crate) fn claims(&self, path: &Path, config: &AppConfig) -> bool {
        let entries = self.entries(config);

        match self.entries {
            Entries::Bare | Entries::Hashed => {
                crate::formats::text_formats::matches_configured_extension(path, entries)
            }
            Entries::Compound => crate::formats::archive_formats::claims_in(path, entries),
            Entries::Name => crate::formats::text_formats::matches_configured_name(path, entries),
        }
    }

    /// Reads this row's list from `ini`: sanitized value when `key` is present (empty value ->
    /// empty list), else `built_in()`.
    ///
    /// CONTRACT: present key keeps sanitized file order (trimmed, lowercased, deduped, invalid
    /// entries dropped); absent key returns built-in, which
    /// `src/config/config/ini_mapping.rs::AppConfig::differs` reports as missing so
    /// `src/config/config/settings_io.rs::AppConfig::load` saves it. ORDER: `repair_older_lists`
    /// runs before `read_all` on both load paths, so app-authored older lists are already
    /// canonicalized here.
    pub(crate) fn read(&self, ini: &Ini) -> Vec<String> {
        match ini.get(self.section, self.key) {
            Some(value) => self.entries.sanitize(&value),
            None => self.built_in(),
        }
    }

    /// Serializes a list for `config.ini`: join, sanitize through `entries`, join again, so written
    /// text re-reads as the same sanitized entries (round-trip tested in
    /// `src/formats/lists/tests.rs::a_list_written_out_of_the_configuration_is_the_list_read_back_from_it`).
    pub(crate) fn write(&self, list: &[String]) -> String {
        self.entries.sanitize(&list.join(",")).join(",")
    }
}

/// `[image]`: master picture list (still and animated), read by in-app decoders or Windows WIC
/// codecs; camera raws live here too, with ImageMagick as fallback when a codec is absent.
/// XREF: `src/formats/lists/built_ins.rs::DEFAULT_IMAGE_EXTENSIONS`, `src/formats/routing.rs::chain`.
pub(crate) const IMAGE: List = List {
    section: "image",
    key: "extensions",
    defaults: DEFAULT_IMAGE_EXTENSIONS,
    before: &[
        IMAGE_EXTENSIONS_WITH_SVG,
        IMAGE_EXTENSIONS_BEFORE_DDS,
        IMAGE_EXTENSIONS_BEFORE_SVG,
        IMAGE_EXTENSIONS_BEFORE_CODEC_FORMATS,
        IMAGE_EXTENSIONS_BEFORE_AVCI,
        IMAGE_EXTENSIONS_BEFORE_THE_WIC_SPELLINGS,
    ],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.image_extensions,
    set: |config, list| config.image_extensions = list,
};

/// `[vector]`: drawings — `svg`/`svgz` drawn by WebView2, `wmf`/`emf` by the drawing layer, EPS
/// spellings read for their embedded preview picture (`DEFAULT_VECTOR_EXTENSIONS`).
pub(crate) const VECTOR: List = List {
    section: "vector",
    key: "extensions",
    defaults: DEFAULT_VECTOR_EXTENSIONS,
    before: &[
        VECTOR_EXTENSIONS_BEFORE_SVG,
        VECTOR_EXTENSIONS_BEFORE_THE_EPS_SPELLINGS,
    ],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.vector_extensions,
    set: |config, list| config.vector_extensions = list,
};

/// `[design]`: layered documents and project containers holding a flattened picture; the render
/// engine slot is preferred where installed, otherwise the in-app thumbnail reader
/// (`src/formats/routing.rs::chain`).
pub(crate) const DESIGN: List = List {
    section: "design",
    key: "extensions",
    defaults: DEFAULT_DESIGN_EXTENSIONS,
    before: &[
        DESIGN_EXTENSIONS_WITH_CDR,
        DESIGN_EXTENSIONS_BEFORE_CDR_AND_PROCREATE,
        DESIGN_EXTENSIONS_BEFORE_AI,
    ],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.design_extensions,
    set: |config, list| config.design_extensions = list,
};

/// `[font]`: WebView2 specimen fonts (`ttf`, `otf`, `ttc`, `woff`, `woff2`); `repaired: false`,
/// `before` empty. An older file lacks the section/key and gets the built-in list on read.
pub(crate) const FONT: List = List {
    section: "font",
    key: "extensions",
    defaults: DEFAULT_FONT_EXTENSIONS,
    before: &[],
    entries: Entries::Bare,
    repaired: false,
    held: |config| &config.font_extensions,
    set: |config, list| config.font_extensions = list,
};

/// `[audio]`: every sound in one list; which player (Windows media engine vs FFmpeg) handles a
/// file is a per-file machine answer, not the list's. New with its kind: `repaired: false`.
pub(crate) const AUDIO: List = List {
    section: "audio",
    key: "extensions",
    defaults: DEFAULT_AUDIO_EXTENSIONS,
    before: &[],
    entries: Entries::Bare,
    repaired: false,
    held: |config| &config.audio_extensions,
    set: |config, list| config.audio_extensions = list,
};

/// `[video]`: containers/streams played by the Windows media engine in this app's own window
/// (pins resize/maximize); only used when FFmpeg is not installed. With FFmpeg installed, FFmpeg
/// plays both `[video]` and `[ffmpeg]`.
/// XREF: `DEFAULT_VIDEO_EXTENSIONS`, `src/formats/video_formats.rs`.
pub(crate) const VIDEO: List = List {
    section: "video",
    key: "extensions",
    defaults: DEFAULT_VIDEO_EXTENSIONS,
    before: &[VIDEO_EXTENSIONS_BEFORE_THE_SPLIT],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.video_extensions,
    set: |config, list| config.video_extensions = list,
};

/// `[ffmpeg]`: the rest of the pre-split `[video]` list, handed to FFmpeg's `ffplay` and not
/// playable by this app's own window. Without FFmpeg installed these names have no player at all;
/// with it, FFmpeg plays both video lists.
/// XREF: `DEFAULT_FFMPEG_EXTENSIONS`, `src/formats/video_formats.rs`.
pub(crate) const FFMPEG: List = List {
    section: "ffmpeg",
    key: "extensions",
    defaults: DEFAULT_FFMPEG_EXTENSIONS,
    before: &[],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.ffmpeg_extensions,
    set: |config, list| config.ffmpeg_extensions = list,
};

/// `[archive]`: only `Entries::Compound` row; entries are extensions or dotted names such as
/// `tar.gz`, matched by `src/formats/archive_formats.rs::claims_in` against the lowercased
/// whole-name tail. Read by the in-app archive listing.
pub(crate) const ARCHIVE: List = List {
    section: "archive",
    key: "extensions",
    defaults: DEFAULT_ARCHIVE_EXTENSIONS,
    before: &[ARCHIVE_EXTENSIONS_BEFORE_THE_COMICS],
    entries: Entries::Compound,
    repaired: true,
    held: |config| &config.archive_extensions,
    set: |config, list| config.archive_extensions = list,
};

/// `[office]`: Office documents; the owning Office application (`Reader::Office`, where
/// installed) is asked first, then the render engine slot (LibreOffice or CLI office converter).
/// XREF: `src/formats/office_formats.rs::page_engine`, `src/formats/routing.rs::chain`.
pub(crate) const OFFICE: List = List {
    section: "office",
    key: "extensions",
    defaults: DEFAULT_OFFICE_EXTENSIONS,
    before: &[],
    entries: Entries::Bare,
    repaired: false,
    held: |config| &config.office_extensions,
    set: |config, list| config.office_extensions = list,
};

/// `[ebook]`: one kind, two readers — PDF spellings (`pdf`, `pdfa`, `epdf`) drawn by the PDF
/// reader, comic containers (`cbz`, `cbr`, `cbc`) whose first plate
/// `src/readers/comic_preview.rs` decodes.
/// XREF: `DEFAULT_EBOOK_EXTENSIONS`, `src/formats/ebook_formats.rs::page_spelling`.
pub(crate) const EBOOK: List = List {
    section: "ebook",
    key: "extensions",
    defaults: DEFAULT_EBOOK_EXTENSIONS,
    before: &[],
    entries: Entries::Bare,
    repaired: false,
    held: |config| &config.ebook_extensions,
    set: |config, list| config.ebook_extensions = list,
};

/// `[libre]`: documents handed to the render engine (LibreOffice or CLI office converter) — names
/// no in-app reader handles. XREF: `DEFAULT_LIBRE_EXTENSIONS`, `src/formats/libre_formats.rs`.
pub(crate) const LIBRE: List = List {
    section: "libre",
    key: "extensions",
    defaults: DEFAULT_LIBRE_EXTENSIONS,
    before: &[LIBRE_EXTENSIONS_WITH_THE_NAMES_THE_ENGINE_CANNOT_READ],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.libre_extensions,
    set: |config, list| config.libre_extensions = list,
};

/// `[magick]`: pictures handed to ImageMagick — formats with no in-app reader and no Windows WIC
/// codec; also the fallback behind in-app/WIC readers when a native read fails (e.g. raw, `cur`,
/// `rle` names whose WIC codec is absent). Camera raws default to `[image]`, not here.
/// XREF: `DEFAULT_MAGICK_EXTENSIONS`, `src/formats/magick_formats.rs`.
pub(crate) const MAGICK: List = List {
    section: "magick",
    key: "extensions",
    defaults: DEFAULT_MAGICK_EXTENSIONS,
    before: &[
        MAGICK_EXTENSIONS_BEFORE_THE_REST,
        MAGICK_EXTENSIONS_BEFORE_THE_NATIVE_MOVES,
    ],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.magick_extensions,
    set: |config, list| config.magick_extensions = list,
};

/// `[peazip]`: archives, installers, single-stream compressors and disk images handled by
/// installed PeaZip backends (7z for most; FreeArc for `arc`; zpaq for `zpaq`; zstd for
/// `zst`/`tzst` and a user-added `zstd`; `br`/`bcm`/`lpaq8` are name-only cards with no listing
/// process). No in-app reader.
/// XREF: `DEFAULT_PEAZIP_EXTENSIONS`, `src/formats/peazip_formats.rs::Backend`.
pub(crate) const PEAZIP: List = List {
    section: "peazip",
    key: "extensions",
    defaults: DEFAULT_PEAZIP_EXTENSIONS,
    before: &[
        PEAZIP_EXTENSIONS_BEFORE_THE_HELP_FILE,
        PEAZIP_EXTENSIONS_BEFORE_THE_EBOOKS,
        PEAZIP_EXTENSIONS_BEFORE_THE_BACKENDS,
    ],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.peazip_extensions,
    set: |config, list| config.peazip_extensions = list,
};

/// `[calibre]`: books handed to the ebook conversion engine (Calibre `ebook-convert`), the only
/// way this app draws a page of one.
/// XREF: `DEFAULT_CALIBRE_EXTENSIONS`, `src/formats/calibre_formats.rs`.
pub(crate) const CALIBRE: List = List {
    section: "calibre",
    key: "extensions",
    defaults: DEFAULT_CALIBRE_EXTENSIONS,
    before: &[
        CALIBRE_EXTENSIONS_WITH_THE_HELP_FILE,
        CALIBRE_EXTENSIONS_BEFORE_THE_EBOOKS,
    ],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.calibre_extensions,
    set: |config, list| config.calibre_extensions = list,
};

/// `[f3d]`: models/scenes handed to installed `f3d`; no in-app model renderer. Walked by repair
/// because `dxf` was added after files existed; `before` holds the pre-`dxf` list.
/// XREF: `DEFAULT_F3D_EXTENSIONS`, `src/formats/f3d_render.rs`.
pub(crate) const F3D: List = List {
    section: "f3d",
    key: "extensions",
    defaults: DEFAULT_F3D_EXTENSIONS,
    before: &[F3D_EXTENSIONS_BEFORE_DXF],
    entries: Entries::Bare,
    repaired: true,
    held: |config| &config.f3d_extensions,
    set: |config, list| config.f3d_extensions = list,
};

/// `[text]` key `extensions` (`Entries::Hashed`): extensions previewed as text; admits `#` for
/// `C#`/`F#` sources. Only row using `Entries::Hashed`.
pub(crate) const TEXT: List = List {
    section: "text",
    key: "extensions",
    defaults: DEFAULT_TEXT_EXTENSIONS,
    before: &[],
    entries: Entries::Hashed,
    repaired: false,
    held: |config| &config.text_extensions,
    set: |config, list| config.text_extensions = list,
};

/// `[text]` key `names` (`Entries::Name`): repository file names with no real extension
/// (`.gitignore`, `Makefile`); matched whole-name, leading dot stripped.
/// XREF: `src/formats/text_formats.rs::matches_configured_name`.
pub(crate) const NAMES: List = List {
    section: "text",
    key: "names",
    defaults: DEFAULT_TEXT_NAMES,
    before: &[],
    entries: Entries::Name,
    repaired: false,
    held: |config| &config.text_names,
    set: |config, list| config.text_names = list,
};

/// Every list row. Order is the table's own, not file order: `ordered_text` sorts `config.ini`
/// sections alphabetically. ORDER: `held` and `put` walk this array in step (zipped by index), so
/// both must see the same order; resets and tests iterate it.
pub(crate) const LISTS: &[List] = &[
    ARCHIVE, AUDIO, CALIBRE, DESIGN, EBOOK, F3D, FONT, FFMPEG, IMAGE, LIBRE, MAGICK, OFFICE,
    PEAZIP, TEXT, NAMES, VECTOR, VIDEO,
];

/// Reads every row from `ini` into `config`: present key -> sanitized value (empty value -> empty
/// list), absent key -> built-in list.
///
/// CONTRACT: absent keys leave built-ins in config; `AppConfig::differs`
/// (`src/config/config/ini_mapping.rs`) then sees missing keys and `AppConfig::load`
/// (`src/config/config/settings_io.rs`) saves the file. ORDER: `repair_older_lists` must run on
/// `ini` before this (both `load` and `reload_from_disk` do).
pub(crate) fn read_all(ini: &Ini, config: &mut AppConfig) {
    for list in LISTS {
        (list.set)(config, list.read(ini));
    }
}

/// Writes every row from `config` into `ini` as sanitized comma-joined text (`List::write`).
pub(crate) fn write_all(config: &AppConfig, ini: &mut Ini) {
    for list in LISTS {
        ini.set(
            list.section,
            list.key,
            Some(list.write((list.held)(config))),
        );
    }
}

/// Snapshot of every row's configured list in `LISTS` order, restored with `put`.
///
/// WHY: `src/config/config/settings_io.rs::AppConfig::reset_to_recommended` snapshots lists before
/// replacing `self` with `Default` and restores them via `put`; `reset_extension_lists` instead
/// calls `reset_built_in`.
/// INVARIANT: every list field added to `AppConfig` needs a `LISTS` row — a field with no row is
/// never written or reset, and no test catches that
/// (`every_row_names_a_list_a_fresh_configuration_holds` only checks that each row's accessor
/// matches its built-in list).
pub(crate) fn held(config: &AppConfig) -> Vec<Vec<String>> {
    LISTS
        .iter()
        .map(|list| (list.held)(config).to_vec())
        .collect()
}

/// Restores every row's list from a `held` snapshot, zipping `LISTS` with `taken` by index.
/// CONTRACT: `taken` must come from `held` on this table; missing tail items leave rows untouched
/// and extra items are ignored.
pub(crate) fn put(config: &mut AppConfig, taken: Vec<Vec<String>>) {
    for (list, held) in LISTS.iter().zip(taken) {
        (list.set)(config, held);
    }
}

/// Sets every row's list to `List::built_in`; called from `AppConfig::default` (via
/// `with_built_in_lists`) and from `reset_extension_lists`.
pub(crate) fn reset_built_in(config: &mut AppConfig) {
    for list in LISTS {
        (list.set)(config, list.built_in());
    }
}

/// Order-insensitive equality of two sanitized lists (same length, every canonical entry present).
/// Precondition: both inputs are deduplicated (callers pass `Entries::sanitize` output or
/// `built_in()`), so length + containment equals set equality; duplicates would break it.
fn same_entries(list: &[String], canonical: &[String]) -> bool {
    list.len() == canonical.len() && canonical.iter().all(|entry| list.contains(entry))
}

/// Rewrites app-authored older or reordered built-in lists in `ini` to current `built_in()` text.
///
/// CONTRACT: returns `true` iff at least one key was rewritten. Walks rows with `repaired: true`
/// and skips absent keys. A row is rewritten only when its sanitized entries equal the current
/// built-in set (reordered) or one of its `before` snapshots, and differ from canonical order.
///
/// WHY: lists are only read from `config.ini` (no tray editor; resets write built-ins), so a list
/// differing from built-in is either an app-written older list or a hand edit. Entry-set matching
/// rewrites the former and leaves any added/removed/respelled entry untouched. Trade-off: a user
/// who manually trims a list to exactly an older snapshot gets the removed entry back.
///
/// GOTCHA: idempotent — an already-canonical list is not rewritten, avoiding mtime churn that
/// `src/main.rs::watch_the_configuration` would reload as an edit.
pub(crate) fn repair_older_lists(ini: &mut Ini) -> bool {
    let mut repaired = false;

    for list in LISTS.iter().filter(|list| list.repaired) {
        let Some(value) = ini.get(list.section, list.key) else {
            continue;
        };

        let held = list.entries.sanitize(&value);
        let canonical = list.built_in();
        let written_by_the_app = same_entries(&held, &canonical)
            || list
                .before
                .iter()
                .any(|older| same_entries(&held, &list.entries.sanitize(older)));

        // GOTCHA: skip already-canonical lists so no mtime change wakes the config watcher
        // (`src/main.rs::watch_the_configuration`).
        if written_by_the_app && held != canonical {
            ini.set(list.section, list.key, Some(canonical.join(",")));
            repaired = true;
        }
    }

    repaired
}
