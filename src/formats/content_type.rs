//! Content-based override of a file's name: what its own bytes say it is, where that differs.
//!
//! INVARIANT: an engine (`Office` applications, `LibreOffice`, FFmpeg) is only handed content
//! that belongs to it. `office_formats::container_kind` is the older Office-only header check;
//! this module asks the same question for every kind and can override the name: a `.docx`
//! whose bytes are an MP4 is played as video, a `.cdr` that is a PNG gets the picture preview.
//! Content no kind previews (executable, unplayed audio, unknown format) answers
//! `Content::Foreign`, which leaves every engine unstarted.
//!
//! Three lookups answer, in order:
//! - `infer` crate (`infer::get`): common signatures for pictures, video containers, PDF,
//!   fonts and archives.
//! - `signatures::SIGNATURES`: this app's own tests for formats `infer` lacks that its lists
//!   carry: pictures (including formats only `ImageMagick` develops), `PeaZip` archives,
//!   drawings, `LibreOffice` documents, `Calibre` ebooks, sounds, FFmpeg/video containers and raw
//!   streams. A test may
//!   be a magic (transport-stream sync byte, MXF partition key, WordPerfect header), a start
//!   code plus header (H.264 SPS), or a shape FFmpeg's demuxer scores (see
//!   `src/formats/content_type/signatures.rs` module doc for the three kinds of name deliberately
//!   absent). Transport streams reuse
//!   `video_formats::has_mpegts_packets`; the same header question
//!   `office_formats::container_kind` and `src/readers/pdf_preview.rs::has_pdf_header_in` ask.
//! - `probe::KIND_BY_NAME` via `probe::kind_by_name`: names no head settles — video names no
//!   demuxer reads, Libre/Calibre container-or-text names (`fodg`/`fodp`/`fodt`/`vdx`, …), ebooks
//!   with no signature; the name decides. `probe::GUARDS` asks a byte question first for names
//!   shared by two formats.
//!
//! Name conflicts (`probe::GUARDS`):
//! - `.pdb`: Palm OS database (ebook the render engine's filters read) or Microsoft program
//!   database (no preview). Only a Palm header starts an engine; anything else answers
//!   `Foreign` (see `matchers::palm_ebook_or_program_database`). A Mobipocket `.pdb` is caught
//!   earlier by the `BOOK`/`MOBI` signature.
//! - `.vhd`: disk image (listing engine) or VHDL source (text lists). `.dif`: DV stream (FFmpeg)
//!   or spreadsheet (render engine). Text-looking bytes pick the text kind; otherwise list
//!   order decides (`matchers::vhdl_source_or_disk_image`,
//!   `matchers::spreadsheet_or_dv_stream`).
//!
//! Deliberately not in the tables:
//! - A container is not a kind: zip (OpenDocument, iWork, Office package) and OLE (`.doc`,
//!   `.xls`, `.ppt`) leave the name to decide — which is why a `.docx` that is really a `.doc`
//!   still reaches an engine. Exception: a package declaring its own type at a fixed offset
//!   (`signatures::Matcher::Package`: OpenDocument, StarOffice XML, Krita, EPUB).
//! - A format whose signature is its own text is left to its list name: HTML/JSON to the text
//!   lists (`DEFAULT_TEXT_EXTENSIONS`), SVG to `[vector]`, flat OpenDocument (`fodg`/`fodp`/`fodt`)
//!   and `vdx` to `probe::KIND_BY_NAME`; a name another kind already claimed is not improved by a
//!   prefix match.
//!
//! The probe reads the head once: the front, then the whole `crate::formats::head::PROBE_BYTES`
//! window (4096 bytes) only when the front settles nothing (`Probe::read`); every question is
//! about that head. A file whose content is not on this machine is never opened
//! (`crate::shell::cloud_files`).
//!
//! `Content` outcomes (`probe::Content`):
//! - `Kind(kind)`: content belongs to an app list and disagrees with the name; or the name table
//!   answers a kind outright, where there is no name to disagree with.
//! - `Foreign`: no list claims the format, or a guarded name resolved to the other format (e.g.
//!   a program-database `.pdb`) — nothing shown, no engine started.
//! - `Unknown` (no opinion): nothing matched and the name is not in the name table; content
//!   agrees with the file's own extension; or the file has no extension. The name decides.
//!
//! Answers are cached in `probe::ANSWERS` (`BoundedCache`, 512 entries) keyed by
//! `crate::formats::head::Key` (path + mtime + len). Repeated asks in one hover (hook gate
//! `of_with_facts`, router `routing::resolve` -> `answer`) hit the cache; a file edited in place
//! gets a new key and is re-read; `clear_answers` drops all on away flush.

mod matchers;
mod probe;
mod signatures;

pub(crate) use probe::clear_answers;
pub(crate) use probe::of_reaching_config;
pub use probe::{answer, of_with_facts, Content, Probe};

// Test-only imports: caller-facing `of` plus the table names tests read directly.
#[cfg(test)]
use crate::config::config::{AppConfig, PreviewType};
#[cfg(test)]
use matchers::is_declared_package;
#[cfg(test)]
use probe::{classify, detected_names, kind_by_name, KIND_BY_NAME};
#[cfg(test)]
pub(crate) use probe::{count_entry_reads_from_now, entry_reads, of};
#[cfg(test)]
use signatures::SIGNATURES;
#[cfg(test)]
use std::path::{Path, PathBuf};

#[cfg(test)]
mod tests;
