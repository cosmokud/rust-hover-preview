//! Text previews: one frame of a text document, styled by its syntax definition, Markdown
//! renderer, ANSI parser, plain-text/RTF path (selected in
//! `src/text/text_preview/document.rs::build_document`), or a registered archive listing text
//! (`src/text/text_preview/document.rs::document` via `listing_text_for`).
//!
//! Pipeline: the file (or a registered archive listing text, see
//! `src/text/text_preview/document.rs::register_listing_text`) is read and decoded into a
//! `CachedDocument`, the lines on screen are styled into runs, laid out for the box the caller asks
//! for, and painted with GDI into a BGRA frame — the same frame shape a decoded image arrives in,
//! so everything downstream (the layered surface, the spinner, the hover generation check) is
//! unchanged.
//!
//! Two calls share that work: `src/text/text_preview/frame.rs::measure` answers "how big is this
//! preview?" before anything is painted; `src/text/text_preview/frame.rs::render_scrolled` (or
//! `render_scrolled_held`, which skips the file stat and uses the cached document) lays the same
//! document out for the box the layout settled on and fills it.
//!
//! CONTRACT: `src/text/text_preview/document.rs::document` caches the parsed document in
//! `DOCUMENTS` keyed by `DocKey` (path, mtime, len, markdown mode, theme, and
//! `text_theme::generation()` for custom theme files); `font_scale_percent` is deliberately not in
//! the key because styled lines are size-independent. A hit costs a layout instead of a
//! read+parse; a theme switch is a new key and re-reads/rebuilds the document. Styled line windows
//! are cached per document (`WindowCache`), so repaints and scrolls reuse styling.

mod caret;
mod document;
mod frame;
mod layout;
mod markdown;
mod source;

pub use caret::{moved, Motion};
#[cfg(test)]
pub(crate) use document::document_stat_count;
#[cfg(test)]
pub use document::drawn_lines;
pub(crate) use document::{
    clear_document_workspace, clear_documents, document_bytes_held, drop_the_oldest_document,
    drop_the_oldest_listing_text, listing_texts_bytes_held, register_listing_text,
};
pub use document::{drawn_lines_held, find_all, find_next, text_of, Place};
pub use frame::{
    caret_rect, extend_word_selection, is_word_character, line_in, measure, position_in,
    render_scrolled, render_scrolled_held, run_at, word_in, FindHighlights, FrameLine,
    PaintedFrame, ScrollBar, Selection, TextCaret, TextFrame, TextPreviewOptions,
};
#[cfg(test)]
pub(crate) use frame::{frame_render_count, shifted_frame_count};
// Test-only re-export: tests build synthetic `TextFrame` runs rather than painting a document
// (see `src/text/text_preview/tests.rs` and `src/ui/preview_window/tests/text_selection.rs`).
#[cfg(test)]
pub use frame::FrameRun;
pub use layout::scroll_line_at_track_y;

#[cfg(test)]
mod tests;
