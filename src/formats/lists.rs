//! Every extension list this app holds, and the one place a list is written down.
//!
//! One `List` row per list in [`LISTS`]: each kind list plus `NAMES` (the `[text] names` key a
//! dot file such as `.gitignore` is matched by). A row carries the `config.ini` section/key,
//! built-in entries and older shipped spellings (`built_ins`), the entry rule (`Entries`),
//! whether `repair_older_lists` walks it, and the `AppConfig` field getter/setter. Everything
//! that touches lists — `read_all`, `write_all`, `reset_built_in`, the settings-reset
//! `held`/`put` pair, `repair_older_lists`, and the per-row `claims` lookup — iterates this
//! table, so a new kind/list is a new row, not a new module.
//!
//! WHY: the per-list modules this replaces each held a `pub const` plus its own copy of the
//! read/sanitise/reset code; adding a kind meant ~six edits across three files with nothing to
//! fail when one was missed. `archive` (dotted compounds like `tar.gz`) and `NAMES` (file names,
//! not extensions) are distinct `Entries` rules rather than copy-pasted sanitisers for that
//! reason.
//!
//! Submodules: `sanitize` (entry rules), `built_ins` (shipped and historical lists),
//! `list_store` (the `List` row, [`LISTS`], and the table-wide operations).
//!
//! GOTCHA: the `#[cfg(test)]` imports below (`AppConfig`, `Ini`) look unused from this file;
//! `src/formats/lists/tests.rs` reaches them through `use super::*`.

#[cfg(test)]
use crate::config::config::AppConfig;
#[cfg(test)]
use configparser::ini::Ini;

mod built_ins;
mod list_store;
mod sanitize;

// Public surface of the table: lists are read through their rows, never through raw strings, so
// many names below are reached only by tests. `allow(unused_imports)` because a re-export no
// build path reaches would otherwise trip the unused-import lint.
#[allow(unused_imports)]
pub use built_ins::{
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
#[allow(unused_imports)]
pub(crate) use list_store::{
    held, put, read_all, repair_older_lists, reset_built_in, write_all, List, ARCHIVE, AUDIO,
    CALIBRE, DESIGN, EBOOK, F3D, FFMPEG, FONT, IMAGE, LIBRE, LISTS, MAGICK, NAMES, OFFICE, PEAZIP,
    TEXT, VECTOR, VIDEO,
};
#[allow(unused_imports)]
pub(crate) use sanitize::Entries;
#[allow(unused_imports)]
pub use sanitize::{
    sanitize_archive_extension_list, sanitize_extension_list, sanitize_extensions, sanitize_names,
};

#[cfg(test)]
mod tests;
