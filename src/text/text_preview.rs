//! Text previews: one screenful of a text file, colored by the syntax
//! definition its extension names.
//!
//! The file is read once, decoded, turned into styled lines, laid out for the
//! box the caller asks for, and painted with GDI into a BGRA frame — the same
//! frame shape a decoded image arrives in, so everything downstream (the layered
//! surface, the spinner, the hover generation check) is unchanged.
//!
//! Two calls share that work. `measure` answers "how big is this preview?"
//! before anything is painted, the way a PDF page's size is resolved before the
//! window is placed; `render` then lays the same document out for the box the
//! layout settled on and fills it. The parsed document is cached per file, mode
//! and theme, so a second hover, a theme switch or a repaint costs a layout
//! instead of a parse.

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
// A run is what a line is made of, and it is named only by the tests that build lines of their
// own rather than painting a document.
#[cfg(test)]
pub use frame::FrameRun;
pub use layout::scroll_line_at_track_y;

#[cfg(test)]
mod tests;
