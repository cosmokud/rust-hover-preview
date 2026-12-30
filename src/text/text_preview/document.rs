//! Parsed text documents: decoded text, line index, producer choice, caches, and styled line
//! windows built on demand.
//!
//! No painting or layout here. Answers what a document is, how many lines it has
//! (`total_lines`), how far a preview may scroll (`scrollable_lines`), and which spans a line
//! carries; [`styled_window`] returns only the requested window and caches it per document.
//!
//! Producer choice is in [`build_document`]: `rtf` -> `Producer::Plain` (stripped RTF);
//! Markdown extension + `MarkdownMode::Rendered` -> `Producer::Markdown`
//! (`super::markdown::window_markdown`); `wants_ansi` extensions -> `Producer::Ansi`
//! (`super::source::push_ansi_spans`); otherwise `Producer::Highlighted` (`window_highlighted`).
//! Registered archive listings bypass `build_document` as `Producer::Listing`
//! (`TextDoc::listing`).

use super::frame::{is_word_character, Selection, TextPreviewOptions};
use super::markdown::{rendered_line_count, window_markdown};
use super::source::{push_ansi_spans, read_source, strip_rtf, AnsiPalette};
use crate::config::config::{MarkdownMode, TextTheme};
use crate::text::text_paint::{blend, rgb, text_style, TextStyle, BODY_LEVEL};
use crate::text::text_theme::{self, LoadedTheme};
use once_cell::sync::Lazy;
use std::cell::RefCell;
use std::collections::HashMap;
use std::path::{Path, PathBuf};
#[cfg(test)]
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex};
use std::time::SystemTime;
use syntect::easy::HighlightLines;
use syntect::highlighting::HighlightState;
use syntect::parsing::{ParseState, SyntaxReference, SyntaxSet};

/// Max document lines a preview can scroll/reach: `scrollable_lines` clamp, `drawn_text` cap, and
/// rendered Markdown `MarkdownBuilder::push_line` freeze. Bounds how far one hover walks a file.
pub(super) const MAX_DOC_LINES: usize = 2000;
/// Lines between parse checkpoints (recorded at multiples of this line index). Backward jumps
/// resume from the newest pushed checkpoint `<= first` (typically < 32 re-styled lines); forward
/// jumps from `SyntaxProgress::frontier`. GOTCHA: no-checkpoint fallback in `SyntaxProgress::continuation`.
const CHECKPOINT_INTERVAL_LINES: usize = 32;
/// Capacity of `SyntaxProgress::checkpoints`; `remember_checkpoint` drops index 0 (oldest, FIFO).
const CHECKPOINT_MAX_ENTRIES: usize = 192;
/// Capacity of `WindowCache::windows`. GOTCHA: FIFO (`styled_window` evicts index 0; hits do not
/// reorder); a hit answers whenever `covers(first, count)` holds.
const WINDOW_CACHE_MAX_ENTRIES: usize = 6;
/// Soft cap on `SYNTAX_PROGRESS` entries per thread. GOTCHA: clears the whole map when
/// `len() > 8` (next `window_highlighted`), not per-entry LRU; 9 entries can exist briefly.
const SYNTAX_PROGRESS_MAX_ENTRIES: usize = 8;
/// Entry capacity of `DOCUMENTS` (`BoundedCache` LRU). CONTRACT: backstop beside the shared
/// `others_cache_mb` byte budget (`src/config/config/defaults.rs::others_cache_limit_bytes` ->
/// `src/others_cache.rs::trim`, which evicts one LRU document at a time via
/// `drop_the_oldest_document`).
const DOC_CACHE_MAX_ENTRIES: usize = 256;
/// Decoded document: text, line-start table, producer, and optional rendered-line count.
/// Styling is not stored: `line_starts` (one `usize` per line) + `rendered_lines` suffice for
/// `total_lines`/`scrollable_lines`; spans are built on demand by [`styled_window`].
pub(super) struct TextDoc {
    pub(super) text: String,
    /// Byte offsets of line starts (`len()` = line count). CONTRACT: starts with `0`; a `\n` at
    /// the last byte adds no empty final line.
    line_starts: Vec<usize>,
    /// Rendered line count when the producer draws its own lines (rendered Markdown), else `None`.
    /// CONTRACT: `total_lines` uses this for scroll position/scrollbar/note; set from
    /// `super::markdown::rendered_line_count` (trailing blanks dropped, capped `MAX_DOC_LINES`).
    rendered_lines: Option<usize>,
    producer: Producer,
    /// `super::source::read_source` hit `READ_LIMIT_BYTES` (2 MiB) before EOF; `super::layout::layout`
    /// uses it in the remaining-lines note (`… N more lines (file truncated)`). `false` for listings.
    pub(super) read_truncated: bool,
}

impl TextDoc {
    /// `Producer::Listing` document from a registered listing text (`register_listing_text`):
    /// indexes `text` directly, no `read_source`/`build_document`, `read_truncated: false`.
    fn listing(text: String) -> Self {
        Self {
            line_starts: line_starts(&text),
            rendered_lines: None,
            producer: Producer::Listing,
            read_truncated: false,
            text,
        }
    }

    /// Lines to show: `rendered_lines` when set (rendered Markdown), else `line_starts.len()`.
    pub(super) fn total_lines(&self) -> usize {
        self.rendered_lines.unwrap_or(self.line_starts.len())
    }

    /// `total_lines()` clamped to `MAX_DOC_LINES`; bounds scroll position, scrollbar, `drawn_text`.
    pub(super) fn scrollable_lines(&self) -> usize {
        self.total_lines().min(MAX_DOC_LINES)
    }

    /// Document line `index` without trailing `\n`. CONTRACT: panics if `index >= line_starts.len()`;
    /// read sources are pre-stripped of `\r` and tab-expanded by `super::source::read_source`.
    fn line(&self, index: usize) -> &str {
        let start = self.line_starts[index];
        let end = self
            .line_starts
            .get(index + 1)
            .copied()
            .unwrap_or(self.text.len());

        self.text[start..end].trim_end_matches('\n')
    }
}

/// Which builder turns lines into styled spans; chosen in `build_document` / `TextDoc::listing`.
#[derive(Clone)]
enum Producer {
    /// Syntect highlighting (`window_highlighted`); state carries across lines via `SYNTAX_PROGRESS`.
    Highlighted { syntax: &'static SyntaxReference },
    /// Rendered Markdown (`super::markdown::window_markdown`), not raw source lines.
    Markdown,
    /// Uncoloured `source` scope style, e.g. stripped RTF (`window_plain`).
    Plain,
    /// Archive listing text: `source` style words + PUA icon glyph in the archive card's icon face
    /// (`src/text/archive_preview.rs::icon_face`, `window_listing`); WHY: text font lacks PUA glyphs.
    Listing,
    /// ANSI SGR text parsed per line (`src/text/text_preview/source.rs::push_ansi_spans`, `window_ansi`).
    Ansi,
}

/// Styled lines for a range of one document. CONTRACT: `first` is the absolute document line of
/// `lines[0]`; index by absolute line number via `TextWindow::line`, never local offset.
pub(super) struct TextWindow {
    pub(super) first: usize,
    pub(super) lines: Vec<DocLine>,
}

impl TextWindow {
    /// Styled line at absolute document line `index`, or `None` outside this window.
    pub(super) fn line(&self, index: usize) -> Option<&DocLine> {
        self.lines.get(index.checked_sub(self.first)?)
    }

    /// Whether this window contains every line in `[first, first + count)`.
    fn covers(&self, first: usize, count: usize) -> bool {
        self.first <= first && self.first + self.lines.len() >= first + count
    }
}

/// Per-document highlighter progress for `SYNTAX_PROGRESS`: frontier line/state plus periodic
/// checkpoints. States are syntect stacks/captures (small), not lines; highlighting is sequential.
struct SyntaxProgress {
    /// Next line to parse, and the syntect state that resumes exactly there.
    frontier: usize,
    frontier_state: (HighlightState, ParseState),
    /// `(line, state)` resume points in push order, FIFO-dropped at `CHECKPOINT_MAX_ENTRIES`.
    checkpoints: Vec<(usize, HighlightState, ParseState)>,
}

impl SyntaxProgress {
    /// Resume point `(line, state)` at or before `first`: `(frontier, frontier_state)` if
    /// `frontier <= first`, else the last pushed checkpoint `<= first`. GOTCHA: with `frontier > first`
    /// and no checkpoint `<= first`, returns line 0 with `frontier_state` (state at `frontier`).
    fn continuation(&self, first: usize) -> (usize, HighlightState, ParseState) {
        if self.frontier <= first {
            let (highlight, parse) = self.frontier_state.clone();
            return (self.frontier, highlight, parse);
        }

        self.checkpoints
            .iter()
            .rev()
            .find(|(line, _, _)| *line <= first)
            .map(|(line, highlight, parse)| (*line, highlight.clone(), parse.clone()))
            .unwrap_or_else(|| {
                let (highlight, parse) = self.frontier_state.clone();
                (0, highlight, parse)
            })
    }
}

/// Styled windows for one document (shared cross-thread via `CachedDocument::windows`).
/// INVARIANT: `windows.len() <= WINDOW_CACHE_MAX_ENTRIES`, FIFO; lookups scan newest-first.
#[derive(Default)]
struct WindowCache {
    windows: Vec<Arc<TextWindow>>,
}

/// Parsed document + its caches, held in `DOCUMENTS` and shared as `Arc`; removing the cache entry
/// does not invalidate an `Arc` held by a page.
pub(super) struct CachedDocument {
    /// Cache key; also keys the thread-local `SYNTAX_PROGRESS` map.
    pub(super) key: DocKey,
    pub(super) doc: TextDoc,
    windows: Mutex<WindowCache>,
    /// Drawn line texts (`drawn_text`), up to `scrollable_lines`; read by caret, copy, and search.
    drawn: Mutex<Option<Arc<Vec<String>>>>,
}

impl CachedDocument {
    /// Every drawn line as text (span text concatenated per line), built once and cached in
    /// `self.drawn`; later calls return the cached `Arc`.
    ///
    /// CONTRACT: at most `scrollable_lines()` (`MAX_DOC_LINES`) lines. `rendered_lines.is_none()`
    /// slices `self.doc.line(i)` directly (styling never changes text); rendered Markdown is walked
    /// via `walk_drawn_lines` in `COPY_WINDOW_LINES` windows, each `window_markdown` re-walking from
    /// line 0 (capped at `MAX_DOC_LINES` in `src/text/text_preview/markdown.rs::MarkdownBuilder`).
    /// GOTCHA: failed theme load (`text_theme::loaded` `None`) or aborted walk still caches the
    /// empty/partial `Vec` as `Some` for the document's lifetime.
    /// WHY: bounds caret/search on a large log to `MAX_DOC_LINES` lines, not the whole file.
    fn drawn_text(&self, options: TextPreviewOptions) -> Arc<Vec<String>> {
        if let Ok(held) = self.drawn.lock() {
            if let Some(drawn) = held.as_ref() {
                return Arc::clone(drawn);
            }
        }

        let total = self.doc.scrollable_lines();
        let mut lines: Vec<String> = Vec::with_capacity(total);
        if self.doc.rendered_lines.is_none() {
            for index in 0..total {
                lines.push(self.doc.line(index).to_string());
            }
        } else if total > 0 {
            if let Some(theme) = text_theme::loaded(options.theme) {
                walk_drawn_lines(self, theme, 0, total - 1, |_, text| {
                    lines.push(text);
                    true
                });
            }
        }

        let drawn = Arc::new(lines);
        if let Ok(mut held) = self.drawn.lock() {
            *held = Some(Arc::clone(&drawn));
        }
        drawn
    }
}

thread_local! {
    /// Thread-local highlighter progress per document (`DocKey` -> `SyntaxProgress`).
    /// WHY thread-local: `ParseState` is `!Send` (`StateLevel` can hold an Oniguruma `Region` with
    /// raw pointers), so it cannot live in `DOCUMENTS`; styled windows stay shared. New threads
    /// start empty, costing a bounded re-parse from line 0 up to the requested window end.
    /// GOTCHA: `clear_document_workspace` clears only the calling thread's map.
    static SYNTAX_PROGRESS: RefCell<HashMap<DocKey, SyntaxProgress>> =
        RefCell::new(HashMap::new());
}

/// Cache key for `DOCUMENTS` and `SYNTAX_PROGRESS`: `path`, stat (`modified`, `len`), `theme`,
/// `theme_generation` (custom only; 0 bundled), `markdown_mode`. `font_scale_percent` is excluded:
/// the same styled lines are drawn at any size; only layout depends on scale.
#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) struct DocKey {
    path: PathBuf,
    modified: Option<SystemTime>,
    len: u64,
    theme: TextTheme,
    /// `text_theme::generation()` for `TextTheme::Custom`, else 0; bumped on every tray-menu build
    /// (`text_theme::refresh_custom`), so custom-theme documents miss even if the file is unchanged.
    theme_generation: u64,
    markdown_mode: MarkdownMode,
}

/// Parsed-document cache keyed by `DocKey`: `BoundedCache` LRU (`DOC_CACHE_MAX_ENTRIES`) plus
/// `src/others_cache.rs::trim` byte eviction via `drop_the_oldest_document`; `iter_mru` is MRU-first.
type DocumentCache = crate::cache::BoundedCache<DocKey, Arc<CachedDocument>>;

/// Process-wide parsed-document cache; a poisoned lock makes lookups/trims/clears no-ops (`.ok()`).
static DOCUMENTS: Lazy<Mutex<DocumentCache>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(DOC_CACHE_MAX_ENTRIES)));

/// Key of `LISTING_TEXTS`: archive path plus its stat (`modified`, `len`) at registration.
#[derive(Clone, PartialEq, Eq, Hash)]
struct ListingKey {
    path: PathBuf,
    modified: Option<SystemTime>,
    len: u64,
}

/// Registered archive listing strings (cap 16, LRU) serving pinned archive text documents (see
/// `register_listing_text`). Bytes counted by `listing_texts_bytes_held` against `others_cache_mb`;
/// evicted entries are re-registered on the archive's next load
/// (`src/ui/preview_window/load.rs::load_archive_preview`).
static LISTING_TEXTS: Lazy<Mutex<crate::cache::BoundedCache<ListingKey, Arc<String>>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(16)));

/// Register `text` as the archive listing document for `path` at its current stat.
///
/// CONTRACT: stats `path` (`modified`, `len`), stores in `LISTING_TEXTS` keyed by `(path, modified,
/// len)`, then calls `src/others_cache.rs::trim`; no-op if metadata fails. `document` checks
/// `listing_text_for` before `build_document`, so paint/scroll/copy/search/theme redraw all share
/// one door; a replaced archive misses its new stat and re-registers on next load.
pub(crate) fn register_listing_text(path: &Path, text: String) {
    let Ok(metadata) = std::fs::metadata(path) else {
        return;
    };
    let key = ListingKey {
        path: path.to_path_buf(),
        modified: metadata.modified().ok(),
        len: metadata.len(),
    };
    if let Ok(mut texts) = LISTING_TEXTS.lock() {
        texts.insert(key, Arc::new(text));
    }

    // Enforce the `others_cache_mb` byte budget now, not at the next parse (see
    // `src/others_cache.rs::trim`).
    crate::others_cache::trim();
}

/// Registered listing text for `(path, modified, len)`, if present (`get` promotes MRU); `None` on poison.
fn listing_text_for(path: &Path, modified: Option<SystemTime>, len: u64) -> Option<Arc<String>> {
    let key = ListingKey {
        path: path.to_path_buf(),
        modified,
        len,
    };
    LISTING_TEXTS
        .lock()
        .ok()
        .and_then(|mut texts| texts.get(&key).cloned())
}

/// Estimated bytes held by one `CachedDocument`: `text.capacity().max(len)` +
/// `others_cache::table_bytes(line_starts.len())` + sum of `String::len` over built `drawn` lines
/// (`src/others_cache.rs::held_bytes`). Estimate: drawn lines count content length, 0 until built.
fn bytes_of(document: &CachedDocument) -> usize {
    let text = document.doc.text.capacity().max(document.doc.text.len());
    let index = crate::others_cache::table_bytes(document.doc.line_starts.len());
    let drawn = document
        .drawn
        .lock()
        .ok()
        .and_then(|drawn| {
            drawn
                .as_ref()
                .map(|lines| lines.iter().map(String::len).sum())
        })
        .unwrap_or(0);

    crate::others_cache::held_bytes(text, index, drawn)
}

/// Sum of `bytes_of` over `DOCUMENTS::iter_mru` (`0` on poisoned lock); read by `src/others_cache.rs::trim`.
pub(crate) fn document_bytes_held() -> usize {
    DOCUMENTS
        .lock()
        .map(|cache| {
            cache
                .iter_mru()
                .map(|(_, document)| bytes_of(document))
                .sum()
        })
        .unwrap_or(0)
}

/// Pop the LRU document from `DOCUMENTS`, returning its estimated bytes (`bytes_of`); `None` when
/// empty or poisoned. CONTRACT: only the cache entry is removed; a page holding an `Arc` keeps it
/// alive, so the figure returned is what the cache charged, not necessarily memory freed now.
pub(crate) fn drop_the_oldest_document() -> Option<usize> {
    let mut cache = DOCUMENTS.lock().ok()?;
    let (_, document) = cache.pop_lru()?;

    Some(bytes_of(&document))
}

/// Clear `DOCUMENTS`, then listing texts and this thread's `SYNTAX_PROGRESS`
/// (`clear_document_workspace`; existing `Arc<CachedDocument>` holders unaffected). Called by
/// `src/others_cache.rs::flush` from `src/app/away_flush.rs::flush_the_caches` and pin detach.
pub(crate) fn clear_documents() {
    if let Ok(mut cache) = DOCUMENTS.lock() {
        cache.clear();
    }
    clear_document_workspace();
}

/// Clear `LISTING_TEXTS` and this thread's `SYNTAX_PROGRESS` (`try_borrow_mut`, so a borrowed cell
/// is left intact).
///
/// Callers: `clear_documents` (`src/others_cache.rs::flush` from `src/app/away_flush.rs::flush_the_caches`
/// and `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`) and idle release
/// (`src/ui/preview_window.rs::clear_idle_caches` from `src/ui/preview_window/requests.rs::trim_caches`).
/// Listing texts are byte-budgeted (`others_cache_mb`) and capped at 16; syntax progress is only
/// capped per thread (`SYNTAX_PROGRESS_MAX_ENTRIES`) and cleared only on the calling thread.
pub(crate) fn clear_document_workspace() {
    if let Ok(mut texts) = LISTING_TEXTS.lock() {
        texts.clear();
    }
    SYNTAX_PROGRESS.with(|cell| {
        if let Ok(mut map) = cell.try_borrow_mut() {
            map.clear();
            map.shrink_to_fit();
        }
    });
}

/// All TextMate syntaxes: syntect defaults + `two-face` extras (`extra_no_newlines`), built once on
/// first use (`Lazy` deserializes the dump); syntect lazy-loads contexts (`LazyContexts`) on use.
pub(super) static SYNTAXES: Lazy<SyntaxSet> = Lazy::new(two_face::syntax::extra_no_newlines);

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(super) enum LineBlock {
    #[default]
    Plain,
    /// Fenced/indented code block line (Markdown `end_code_block`); painted with the code band.
    Code,
    /// Block quote line (Markdown `quote_depth > 0`); painted with the quote bar.
    Quote,
}

#[derive(Default, Clone)]
pub(super) struct DocLine {
    pub(super) spans: Vec<Span>,
    pub(super) block: LineBlock,
    /// Extra left indent in characters for nested Markdown lists/quotes (`TextMetrics::indent` * advance).
    pub(super) indent: u8,
}

#[derive(Clone)]
pub(super) struct Span {
    pub(super) text: String,
    pub(super) style: TextStyle,
}

/// Sum of `capacity().max(len())` over `LISTING_TEXTS::iter_mru` (`0` on poison); read by `src/others_cache.rs::trim`.
pub(crate) fn listing_texts_bytes_held() -> usize {
    LISTING_TEXTS
        .lock()
        .map(|texts| {
            texts
                .iter_mru()
                .map(|(_, text)| text.capacity().max(text.len()))
                .sum()
        })
        .unwrap_or(0)
}

/// Pop the LRU listing text, returning its estimated bytes `capacity().max(len())`; `None` if empty/poisoned.
pub(crate) fn drop_the_oldest_listing_text() -> Option<usize> {
    let mut texts = LISTING_TEXTS.lock().ok()?;
    let (_, text) = texts.pop_lru()?;

    Some(text.capacity().max(text.len()))
}

/// The parsed document for `path`, cached in `DOCUMENTS` by `DocKey`.
///
/// CONTRACT: always stats `path` first (`None` if metadata fails) and, on success, counts
/// `DOCUMENT_STATS` under `#[cfg(test)]`; a hit returns the cached `Arc`, a miss builds via
/// `listing_text_for` (registered listing) or `build_document` (`None` not cached), inserts, then
/// runs `src/others_cache.rs::trim`.
pub(super) fn document(path: &Path, options: TextPreviewOptions) -> Option<Arc<CachedDocument>> {
    let metadata = std::fs::metadata(path).ok()?;
    #[cfg(test)]
    DOCUMENT_STATS.fetch_add(1, Ordering::Relaxed);
    let key = DocKey {
        path: path.to_path_buf(),
        modified: metadata.modified().ok(),
        len: metadata.len(),
        theme: options.theme,
        theme_generation: match options.theme {
            TextTheme::Custom(_) => text_theme::generation(),
            _ => 0,
        },
        markdown_mode: options.markdown_mode,
    };

    if let Ok(mut cache) = DOCUMENTS.lock() {
        if let Some(document) = cache.get(&key) {
            return Some(Arc::clone(document));
        }
    }

    let document = Arc::new(CachedDocument {
        key: key.clone(),
        // Registered listing takes precedence over reading `path` as a file: archive bytes are a
        // container, the listing text is the document (see `register_listing_text`).
        doc: match listing_text_for(path, key.modified, key.len) {
            Some(text) => TextDoc::listing((*text).clone()),
            None => build_document(path, options)?,
        },
        windows: Mutex::new(WindowCache::default()),
        drawn: Mutex::new(None),
    });

    if let Ok(mut cache) = DOCUMENTS.lock() {
        cache.insert(key, Arc::clone(&document));
    }

    // Byte-budget trim runs after every fresh insert, not at the next parse (see
    // `src/others_cache.rs::trim`).
    crate::others_cache::trim();

    Some(document)
}

/// Window size used by `walk_drawn_lines` (copy, `find_all`, rendered-Markdown `drawn_text`);
/// keeps each `styled_window` request bounded and cached in `WindowCache`.
const COPY_WINDOW_LINES: usize = 512;

/// Walk drawn lines `first..=last` in `COPY_WINDOW_LINES` chunks, passing each line's concatenated
/// span text to `visit`, stopping on `false`.
/// CONTRACT: inclusive bounds, no-op when `first > last`; returns early on `styled_window` or
/// `window.line` `None`; uses `styled_window`, so rendered Markdown is walked as rendered. Serves
/// `drawn_text`, and via `drawn_lines_held` the copy `text_of` and searches `find_next`/`find_all`.
fn walk_drawn_lines(
    document: &CachedDocument,
    theme: &LoadedTheme,
    first: usize,
    last: usize,
    mut visit: impl FnMut(usize, String) -> bool,
) {
    let mut index = first;
    while index <= last {
        let count = (last - index + 1).min(COPY_WINDOW_LINES);
        let Some(window) = styled_window(&document.key, document, theme, index, count) else {
            return;
        };

        let mut line_index = index;
        while line_index < index + count {
            let Some(line) = window.line(line_index) else {
                return;
            };

            let text: String = line.spans.iter().map(|span| span.text.as_str()).collect();
            if !visit(line_index, text) {
                return;
            }
            line_index += 1;
        }

        index += count;
    }
}

/// Caret position `(document_line, char_column)`; same shape as `Selection::anchor`/`caret`.
/// UNIT: 0-based line into drawn lines; 0-based char index in the line (not bytes, not wrapped rows).
pub type Place = (usize, usize);

/// Test-only drawn lines of `path` (`document` + `CachedDocument::drawn_text`; production uses
/// `drawn_lines_held`, which skips the stat).
/// WHY: caret/search read document lines (not wrapped rows), built once in `CachedDocument::drawn`.
#[cfg(test)]
pub fn drawn_lines(path: &Path, options: TextPreviewOptions) -> Arc<Vec<String>> {
    match document(path, options) {
        Some(document) => document.drawn_text(options),
        None => Arc::new(Vec::new()),
    }
}

/// Count of successful `std::fs::metadata` calls in `document`, for
/// `src/ui/preview_window/tests/text_page_presses.rs::a_warm_caret_move_reads_nothing_from_the_disk`
/// (deterministic count instead of timing; see `document_held`).
#[cfg(test)]
static DOCUMENT_STATS: AtomicU64 = AtomicU64::new(0);

/// Number of successful document stats counted by `DOCUMENT_STATS` (test-only).
#[cfg(test)]
pub(crate) fn document_stat_count() -> u64 {
    DOCUMENT_STATS.load(Ordering::Relaxed)
}

/// Most recently used cached document matching `(path, theme, theme_generation, markdown_mode)`
/// without filesystem access; `None` if none matches or the lock is poisoned.
/// CONTRACT: ignores `modified`/`len`, so an edited file under a live page keeps its old document
/// until the next page put-up goes through `document`; the `iter_mru` scan leaves recency unchanged.
/// WHY: caret/copy/search on a page already on screen skip a stat per key press/repeat.
pub(super) fn document_held(
    path: &Path,
    options: TextPreviewOptions,
) -> Option<Arc<CachedDocument>> {
    let theme_generation = match options.theme {
        TextTheme::Custom(_) => text_theme::generation(),
        _ => 0,
    };

    let cache = DOCUMENTS.lock().ok()?;
    let found = cache
        .iter_mru()
        .find(|(key, _)| {
            key.path == path
                && key.theme == options.theme
                && key.theme_generation == theme_generation
                && key.markdown_mode == options.markdown_mode
        })
        .map(|(_, document)| Arc::clone(document));
    found
}

/// Drawn lines for a page on screen: `document_held` (no stat), falling back to `document` (stats)
/// only when the cache has no match, then `CachedDocument::drawn_text`; empty when no document.
pub fn drawn_lines_held(path: &Path, options: TextPreviewOptions) -> Arc<Vec<String>> {
    match document_held(path, options).or_else(|| document(path, options)) {
        Some(document) => document.drawn_text(options),
        None => Arc::new(Vec::new()),
    }
}

/// Copy text of `selection` in `path`'s document: selected drawn lines sliced by char range and
/// joined with `\r\n` (Windows line breaks).
///
/// CONTRACT: `None` when drawn lines are empty; `Selection` line/char indices are clamped by
/// `text_of_lines`; reads `drawn_lines_held`, not frame rows, so wrapped lines copy unbroken and
/// rendered Markdown copies rendered text. `shortcut:` slices cached lines (up to `MAX_DOC_LINES`);
/// upgrade if copy must span further (`CachedDocument::drawn_text`).
pub fn text_of(path: &Path, options: TextPreviewOptions, selection: Selection) -> Option<String> {
    let lines = drawn_lines_held(path, options);
    if lines.is_empty() {
        return None;
    }

    Some(text_of_lines(&lines, selection))
}

/// Slice `selection` out of `lines` in reading order (`Selection::ordered`) and join with `\r\n`.
/// CONTRACT: char indices, not bytes; `start_line` clamped to last; empty `lines` yields `""`;
/// `end_line > last` becomes `(last, usize::MAX)` (line selection end; see
/// `src/text/text_preview/frame.rs::line_in`).
fn text_of_lines(lines: &[String], selection: Selection) -> String {
    let ((start_line, start_char), (end_line, end_char)) = selection.ordered();
    let last = lines.len().saturating_sub(1);
    let start_line = start_line.min(last);
    // End past the last line -> run to the end of the last line (a
    // `src/text/text_preview/frame.rs::line_in` selection ends at `(line + 1, 0)`, which the last
    // line cannot express).
    let (end_line, end_char) = if end_line > last {
        (last, usize::MAX)
    } else {
        (end_line, end_char)
    };

    let mut taken: Vec<String> = Vec::new();
    for index in start_line..=end_line {
        let Some(text) = lines.get(index) else {
            continue;
        };
        let from = if index == start_line { start_char } else { 0 };
        let to = if index == end_line {
            end_char
        } else {
            usize::MAX
        };
        taken.push(
            text.chars()
                .skip(from)
                .take(to.saturating_sub(from))
                .collect(),
        );
    }

    taken.join("\r\n")
}

/// Next occurrence of the selection's text after the selection, wrapping around the document;
/// `None` if there is no other occurrence or the drawn lines are empty.
///
/// CONTRACT: needle = chars of the selection's first line from `start_char` to line end (whole
/// selected text only for a single-line selection); empty needle -> `None`. Pass 1 searches
/// `start_line` from `start_char + needle.len()` to the end; pass 2 searches lines 0..=`start_line`
/// up to `start_char`, skipping the selected occurrence. Exact case-sensitive char match, no case
/// folding/word boundaries (contrast `find_all`), single-line needle only.
pub fn find_next(
    path: &Path,
    options: TextPreviewOptions,
    selection: Selection,
) -> Option<Selection> {
    let lines = drawn_lines_held(path, options);
    let total = lines.len();
    if total == 0 {
        return None;
    }

    let ((start_line, start_char), (end_line, end_char)) = selection.ordered();
    let start_line = start_line.min(total - 1);
    let to = if start_line == end_line {
        end_char
    } else {
        usize::MAX
    };
    let needle: Vec<char> = lines
        .get(start_line)?
        .chars()
        .skip(start_char)
        .take(to.saturating_sub(start_char))
        .collect();
    if needle.is_empty() {
        return None;
    }

    // Resume char just past the selected occurrence, so the wrap pass does not return it again.
    let resumed_at = start_char + needle.len();

    // Two cached-line passes (no restyle): [start_line..=end] from `resumed_at`, then
    // [0..=start_line] up to `start_char`.
    let search = |from_line: usize, to_line: usize, resumed: usize, stopped: usize| {
        for index in from_line..=to_line {
            let Some(text) = lines.get(index) else {
                continue;
            };
            let from = if index == resumed { resumed_at } else { 0 };
            let to = if index == stopped {
                start_char
            } else {
                usize::MAX
            };
            if let Some(at) = find_in(text, from, to, &needle) {
                return Some((index, at));
            }
        }
        None
    };

    let found = search(start_line, total - 1, start_line, usize::MAX)
        .or_else(|| search(0, start_line, usize::MAX, start_line));

    let (line, at) = found?;
    Some(Selection {
        anchor: (line, at),
        caret: (line, at + needle.len()),
    })
}

/// Every non-overlapping occurrence of `query` in document order (lines top to bottom, left to
/// right), each a `Selection` over the match's char range.
///
/// CONTRACT: empty `query` -> empty vec; each drawn line searched independently (rendered Markdown
/// searched as rendered), so a query containing a newline or spanning two lines never matches while
/// a long line wrapped into frame rows is one string. `case_sensitive` uses `same_character`;
/// `whole_word` adds `word_boundaries_hold` (line edges count as non-word). Advances by
/// `needle.len()` so matches never overlap (`aaaa` has two `aa`). Does not wrap (contrast `find_next`).
pub fn find_all(
    path: &Path,
    options: TextPreviewOptions,
    query: &str,
    case_sensitive: bool,
    whole_word: bool,
) -> Vec<Selection> {
    let needle: Vec<char> = query.chars().collect();
    if needle.is_empty() {
        return Vec::new();
    }

    let lines = drawn_lines_held(path, options);

    let mut found = Vec::new();
    for (index, text) in lines.iter().enumerate() {
        let characters: Vec<char> = text.chars().collect();
        let mut from = 0usize;

        while let Some(at) = find_in_line(&characters, from, &needle, case_sensitive, whole_word) {
            found.push(Selection {
                anchor: (index, at),
                caret: (index, at + needle.len()),
            });
            // Just past the occurrence, so two of them do not overlap: `aaaa` holds two `aa`, not
            // three.
            from = at + needle.len();
        }
    }

    found
}

/// First char index `at >= from` where `needle` matches in `characters`, or `None` when the needle
/// is empty, longer than the line, or `from > len - needle.len()`. Char indices, not bytes.
fn find_in_line(
    characters: &[char],
    from: usize,
    needle: &[char],
    case_sensitive: bool,
    whole_word: bool,
) -> Option<usize> {
    let length = needle.len();
    if length == 0 || characters.len() < length || from > characters.len() - length {
        return None;
    }

    (from..=characters.len() - length).find(|at| {
        let same = characters[*at..*at + length]
            .iter()
            .zip(needle)
            .all(|(found, wanted)| same_character(*found, *wanted, case_sensitive));

        same && (!whole_word || word_boundaries_hold(characters, *at, needle))
    })
}

/// Whole-word match check at `at`: a word-char first/last needle char (`is_word_character`) must not
/// be adjacent to another word char; punctuation ends impose no boundary; line edges count as
/// non-word. Requires non-empty `needle` (callers guarantee via `find_in_line`).
fn word_boundaries_hold(characters: &[char], at: usize, needle: &[char]) -> bool {
    let last = needle.len() - 1;
    let starts_a_word = is_word_character(needle[0]);
    let ends_a_word = is_word_character(needle[last]);

    let before_is_a_word = at
        .checked_sub(1)
        .is_some_and(|before| is_word_character(characters[before]));
    let after_is_a_word = characters
        .get(at + needle.len())
        .is_some_and(|after| is_word_character(*after));

    (!starts_a_word || !before_is_a_word) && (!ends_a_word || !after_is_a_word)
}

/// `found == wanted`, or equal Unicode `to_lowercase()` iterators when `!case_sensitive`.
/// GOTCHA: whole lowercase forms compared; a multi-char lowercase never matches a single other char.
fn same_character(found: char, wanted: char, case_sensitive: bool) -> bool {
    found == wanted || (!case_sensitive && found.to_lowercase().eq(wanted.to_lowercase()))
}

/// First char index of `needle` in `text` within char bounds `[from, to)` (clamped; `to >= from`).
/// CONTRACT: `needle` non-empty (`slice::windows(0)` panics; `find_next` guards); char indices, not bytes.
fn find_in(text: &str, from: usize, to: usize, needle: &[char]) -> Option<usize> {
    let characters: Vec<char> = text.chars().collect();
    let from = from.min(characters.len());
    let to = to.min(characters.len()).max(from);

    characters[from..to]
        .windows(needle.len())
        .position(|window| window == needle)
        .map(|at| from + at)
}

/// Styled lines covering `[first, first + count)`, built on demand and cached in
/// `document.windows` (`WindowCache`, FIFO cap `WINDOW_CACHE_MAX_ENTRIES`).
///
/// CONTRACT: `count` clamped to `total_lines().saturating_sub(first)`; `count == 0` returns an
/// uncached empty window; a cached window satisfying `covers(first, count)` returns as-is (may
/// start earlier/wider); else the producer builds `[first, first + count)` and pushes it. Index by
/// absolute document line via [`TextWindow::line`]; `None` on poisoned `windows` mutex.
/// ORDER: `windows` mutex held during producer run (serializes measure/paint).
/// GOTCHA: FIFO eviction (`remove(0)`), hits do not reorder; rendered Markdown may return fewer
/// lines than requested (`MarkdownBuilder::finish` drops trailing blanks).
pub(super) fn styled_window(
    key: &DocKey,
    document: &CachedDocument,
    theme: &LoadedTheme,
    first: usize,
    count: usize,
) -> Option<Arc<TextWindow>> {
    // Clamp count to document end, else the window can never satisfy `covers` for this request.
    let count = count.min(document.doc.total_lines().saturating_sub(first));

    if count == 0 {
        return Some(Arc::new(TextWindow {
            first,
            lines: Vec::new(),
        }));
    }

    let mut cache = document.windows.lock().ok()?;
    let last = first + count;

    if let Some(window) = cache
        .windows
        .iter()
        .rev()
        .find(|window| window.covers(first, count))
    {
        return Some(Arc::clone(window));
    }

    let window = match &document.doc.producer {
        Producer::Highlighted { syntax } => {
            window_highlighted(&document.doc, key, syntax, theme, first, last)
        }
        Producer::Markdown => window_markdown(&document.doc, theme, first, last),
        // Plain/Listing/Ansi style each line independently; only requested lines are built.
        Producer::Plain => window_plain(&document.doc, theme, first, last),
        Producer::Listing => window_listing(&document.doc, theme, first, last),
        Producer::Ansi => window_ansi(&document.doc, theme, first, last),
    };

    let window = Arc::new(window);
    if cache.windows.len() >= WINDOW_CACHE_MAX_ENTRIES {
        cache.windows.remove(0);
    }
    cache.windows.push(Arc::clone(&window));

    Some(window)
}

/// Build a `TextDoc` for `path`: `super::source::read_source` (`None`/whitespace-only -> `None`),
/// then producer by extension/options.
/// ORDER: `rtf` -> `Plain` (`strip_rtf` joined `\n`); Markdown + `MarkdownMode::Rendered` ->
/// `Markdown` with `rendered_lines = rendered_line_count(..)` (`None` if theme load fails);
/// `wants_ansi` -> `Ansi`; else `Highlighted` via `SYNTAXES.find_syntax_for_file(path)` fallback
/// `find_syntax_plain_text`. GOTCHA: `find_syntax_for_file` re-opens `path` to sniff line 1 when the
/// name/extension matches no syntax. Registered listings never reach here.
fn build_document(path: &Path, options: TextPreviewOptions) -> Option<TextDoc> {
    let source = read_source(path)?;
    if source.text.trim().is_empty() {
        return None;
    }

    let extension = extension_of(path);

    // RTF is markup: reduce to its text once, then treat as plain text.
    if extension == "rtf" {
        let stripped = strip_rtf(&source.text).join("\n");
        return Some(TextDoc {
            line_starts: line_starts(&stripped),
            rendered_lines: None,
            text: stripped,
            producer: Producer::Plain,
            read_truncated: source.truncated,
        });
    }

    if is_markdown_extension(&extension) && options.markdown_mode == MarkdownMode::Rendered {
        let mut document = TextDoc {
            line_starts: line_starts(&source.text),
            rendered_lines: None,
            producer: Producer::Markdown,
            text: source.text,
            read_truncated: source.truncated,
        };

        // Only the walk can count rendered lines; compute now so scroll bounds/scrollbar are ready.
        let theme = text_theme::loaded(options.theme)?;
        document.rendered_lines = Some(rendered_line_count(&document, theme));
        return Some(document);
    }

    // ANSI-art extensions (`wants_ansi`) carry SGR escapes; parse per line, not via a grammar.
    if wants_ansi(&extension) {
        return Some(TextDoc {
            line_starts: line_starts(&source.text),
            rendered_lines: None,
            producer: Producer::Ansi,
            text: source.text,
            read_truncated: source.truncated,
        });
    }

    let syntax_set = &*SYNTAXES;
    let syntax = syntax_set
        .find_syntax_for_file(path)
        .ok()
        .flatten()
        .unwrap_or_else(|| syntax_set.find_syntax_plain_text());

    Some(TextDoc {
        line_starts: line_starts(&source.text),
        rendered_lines: None,
        producer: Producer::Highlighted { syntax },
        text: source.text,
        read_truncated: source.truncated,
    })
}

/// Byte offsets of line starts: begins with `0`; each `\n` not at the last byte pushes `offset + 1`,
/// so a trailing newline adds no empty line. O(n) byte pass; `len()` = document line count.
fn line_starts(text: &str) -> Vec<usize> {
    let mut starts = vec![0usize];
    for (offset, byte) in text.bytes().enumerate() {
        if byte == b'\n' && offset + 1 < text.len() {
            starts.push(offset + 1);
        }
    }
    starts
}

/// Styled window for `Producer::Highlighted`: resumes from this thread's `SYNTAX_PROGRESS`
/// frontier (`frontier <= first`) or a checkpoint `<= first`, styles to `last` (exclusive), keeps
/// lines `>= first`.
/// CONTRACT: stops at `doc.total_lines()`; checkpoints at multiples of `CHECKPOINT_INTERVAL_LINES`;
/// after the walk appends them (`remember_checkpoint` FIFO) and advances `frontier`/`frontier_state`
/// only if `line_index > frontier`. Map cleared wholesale when `len() > SYNTAX_PROGRESS_MAX_ENTRIES`.
/// GOTCHA: `highlight_line` error yields an empty-span `DocLine`, no fallback style.
fn window_highlighted(
    doc: &TextDoc,
    key: &DocKey,
    syntax: &'static SyntaxReference,
    theme: &LoadedTheme,
    first: usize,
    last: usize,
) -> TextWindow {
    let syntax_set = &*SYNTAXES;
    let (start, highlight_state, parse_state) = SYNTAX_PROGRESS.with(|cell| {
        let mut map = cell.borrow_mut();
        // GOTCHA: clears the whole map at > cap, not per-entry LRU eviction.
        if map.len() > SYNTAX_PROGRESS_MAX_ENTRIES {
            map.clear();
        }

        let progress = map.entry(key.clone()).or_insert_with(|| {
            let (highlight_state, parse_state) = HighlightLines::new(syntax, theme.theme()).state();
            SyntaxProgress {
                frontier: 0,
                frontier_state: (highlight_state, parse_state),
                checkpoints: Vec::new(),
            }
        });

        progress.continuation(first)
    });

    let mut highlighter = HighlightLines::from_state(theme.theme(), highlight_state, parse_state);

    let mut lines = Vec::with_capacity(last.saturating_sub(first));
    let mut checkpoints: Vec<(usize, HighlightState, ParseState)> = Vec::new();
    let mut line_index = start;
    while line_index < last && line_index < doc.total_lines() {
        let spans = highlight_line(&mut highlighter, doc.line(line_index), syntax_set);
        if line_index >= first {
            lines.push(DocLine {
                spans,
                block: LineBlock::Plain,
                indent: 0,
            });
        }

        line_index += 1;
        if line_index % CHECKPOINT_INTERVAL_LINES == 0 {
            let (highlight_state, parse_state) = highlighter.state();
            checkpoints.push((line_index, highlight_state.clone(), parse_state.clone()));
            // `highlighter.state()` consumes it; rebuild from the cloned state to continue.
            highlighter = HighlightLines::from_state(theme.theme(), highlight_state, parse_state);
        }
    }

    let (highlight_state, parse_state) = highlighter.state();
    SYNTAX_PROGRESS.with(|cell| {
        if let Ok(mut map) = cell.try_borrow_mut() {
            if let Some(progress) = map.get_mut(key) {
                for (line, highlight_state, parse_state) in checkpoints {
                    remember_checkpoint(progress, line, highlight_state, parse_state);
                }
                if line_index > progress.frontier {
                    progress.frontier = line_index;
                    progress.frontier_state = (highlight_state, parse_state);
                }
            }
        }
    });

    TextWindow { first, lines }
}

/// Append `(line, state)` to `progress.checkpoints`, dropping index 0 first at `CHECKPOINT_MAX_ENTRIES`.
fn remember_checkpoint(
    progress: &mut SyntaxProgress,
    line: usize,
    highlight_state: HighlightState,
    parse_state: ParseState,
) {
    if progress.checkpoints.len() >= CHECKPOINT_MAX_ENTRIES {
        progress.checkpoints.remove(0);
    }
    progress
        .checkpoints
        .push((line, highlight_state, parse_state));
}

/// Plain window: each line in `first..last.min(total_lines)` is one `source`-scope `BODY_LEVEL` span.
fn window_plain(doc: &TextDoc, theme: &LoadedTheme, first: usize, last: usize) -> TextWindow {
    let style = text_style(&theme.style_for_scopes(&["source"]), BODY_LEVEL);
    let mut lines = Vec::with_capacity(last.saturating_sub(first));

    for index in first..last.min(doc.total_lines()) {
        lines.push(DocLine {
            spans: vec![Span {
                text: doc.line(index).to_string(),
                style,
            }],
            block: LineBlock::Plain,
            indent: 0,
        });
    }

    TextWindow { first, lines }
}

/// Listing window: `listing_spans` per line into indent (base), optional PUA icon glyph (icon face,
/// foreground blended 0.45 toward background like the archive card's `muted`), and remaining name.
/// CONTRACT: base style = `source` scope at `BODY_LEVEL`; icon face from
/// `src/text/archive_preview.rs::icon_face()` (`None` -> plain base style); only first non-space char
/// in `U+E000..=U+F8FF` counts. `src/text/archive_preview.rs::listing_text` emits
/// `indent + glyph + two spaces + name` only when `icon_face()` is `Some`.
fn window_listing(doc: &TextDoc, theme: &LoadedTheme, first: usize, last: usize) -> TextWindow {
    let base = text_style(&theme.style_for_scopes(&["source"]), BODY_LEVEL);
    let mut glyph = base;
    if let Some(face) = crate::text::archive_preview::icon_face() {
        glyph.face = face;
        glyph.foreground = blend(base.foreground, rgb(theme.background()), 0.45);
    }

    let mut lines = Vec::with_capacity(last.saturating_sub(first));
    for index in first..last.min(doc.total_lines()) {
        lines.push(DocLine {
            spans: listing_spans(doc.line(index), base, glyph),
            block: LineBlock::Plain,
            indent: 0,
        });
    }

    TextWindow { first, lines }
}

/// Split one listing line into leading-space (base), PUA glyph (glyph style, `U+E000..=U+F8FF`),
/// and remainder (base) spans; one base span when all spaces or first non-space char is outside PUA.
fn listing_spans(text: &str, base: TextStyle, glyph: TextStyle) -> Vec<Span> {
    let plain = |text: &str| {
        vec![Span {
            text: text.to_string(),
            style: base,
        }]
    };
    let Some(at) = text.find(|c: char| c != ' ') else {
        return plain(text);
    };
    let Some(glyph_char) = text[at..].chars().next() else {
        return plain(text);
    };
    if !('\u{E000}'..='\u{F8FF}').contains(&glyph_char) {
        return plain(text);
    }

    let mut spans = Vec::with_capacity(3);
    if at > 0 {
        spans.push(Span {
            text: text[..at].to_string(),
            style: base,
        });
    }
    spans.push(Span {
        text: glyph_char.to_string(),
        style: glyph,
    });
    let rest = &text[at + glyph_char.len_utf8()..];
    if !rest.is_empty() {
        spans.push(Span {
            text: rest.to_string(),
            style: base,
        });
    }
    spans
}

/// ANSI window: each line in `first..last.min(total_lines)` parsed fresh from base style by
/// `src/text/text_preview/source.rs::push_ansi_spans` (`AnsiPalette::new(theme)`); SGR does not carry lines.
fn window_ansi(doc: &TextDoc, theme: &LoadedTheme, first: usize, last: usize) -> TextWindow {
    let palette = AnsiPalette::new(theme);
    let base = text_style(&theme.style_for_scopes(&["source"]), BODY_LEVEL);
    let mut lines = Vec::with_capacity(last.saturating_sub(first));

    for index in first..last.min(doc.total_lines()) {
        let mut spans = Vec::new();
        push_ansi_spans(&mut spans, doc.line(index), base, &palette);
        lines.push(DocLine {
            spans,
            block: LineBlock::Plain,
            indent: 0,
        });
    }

    TextWindow { first, lines }
}

/// Highlight one line via syntect (empty-text regions dropped; styles mapped by `text_style(.., BODY_LEVEL)`).
/// CONTRACT: syntect error -> empty `Vec<Span>` (empty `DocLine`, no plain-style fallback).
pub(super) fn highlight_line(
    highlighter: &mut HighlightLines<'_>,
    line: &str,
    syntax_set: &SyntaxSet,
) -> Vec<Span> {
    let Ok(regions) = highlighter.highlight_line(line, syntax_set) else {
        return Vec::new();
    };

    regions
        .into_iter()
        .filter(|(_, text)| !text.is_empty())
        .map(|(style, text)| Span {
            text: text.to_string(),
            style: text_style(&style, BODY_LEVEL),
        })
        .collect()
}

/// Markdown extensions that take `Producer::Markdown` when `markdown_mode` is `Rendered`.
fn is_markdown_extension(extension: &str) -> bool {
    matches!(extension, "md" | "markdown" | "mkd" | "mdown" | "mdx")
}

/// ANSI-art extensions (`nfo`, `ans`, `asc`, `diz`); `super::source::legacy_encoding` maps them to
/// `Cp437`, `build_document` to `Producer::Ansi`.
pub(super) fn wants_ansi(extension: &str) -> bool {
    matches!(extension, "nfo" | "ans" | "asc" | "diz")
}

/// Lowercased extension without dot (`""` if absent/non-UTF-8); used case-insensitively everywhere.
pub(super) fn extension_of(path: &Path) -> String {
    path.extension()
        .and_then(|ext| ext.to_str())
        .unwrap_or("")
        .to_lowercase()
}
