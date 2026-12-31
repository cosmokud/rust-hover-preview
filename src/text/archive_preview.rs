//! Archive previews: an archive's listing as a painted page — summary header over a capped tree.
//!
//! Page: header (`header_runs`), hairline rule, then `Tree::rows` (folders first, indented by
//! depth; file sizes right-aligned; row names cut by `cut_to_width`, never wrapped). Painted
//! via `src/text/text_paint.rs` + `src/text/text_theme.rs` like the text and audio cards; no
//! syntax highlighter is involved. Rows come from
//! `src/readers/archive_listing.rs::listing_for` — reads the archive's own table of contents,
//! never member contents.
//!
//! `measure` returns the box the page wants (`build_page` clamped to `max_width`/`max_height`);
//! `render` paints the same `build_page` for the settled box into a `DibSurface` (BGRA pixels).
//! Neither keeps the `Page`; the cached value is the `Arc<Listing>` from
//! `src/readers/archive_listing.rs::listing_for` (`LISTINGS`, keyed by path + mtime + len).

use crate::config::config::TextTheme;
use crate::readers::archive_listing::{self, ArchiveEntry, Listing};
use crate::text::text_paint::{
    blend, fill_rect, plain_style, rgb, scaled, DibSurface, RunPainter, TextMetrics, TextStyle,
    BODY_LEVEL,
};
use crate::text::text_theme::{self, LoadedTheme};
use once_cell::sync::Lazy;
use std::path::Path;
use windows::Win32::Foundation::{LPARAM, RECT};
use windows::Win32::Graphics::Gdi::{
    CreateCompatibleDC, DeleteDC, EnumFontFamiliesExW, HDC, LOGFONTW, TEXTMETRICW,
};

/// Row cap for a hover card (`Tree::rows`); `Tree::every_row` (pin text) is uncapped.
/// GOTCHA: `build_page` appends its note only when rows exceed box capacity or the listing is
/// capped/truncated/encrypted/empty — rows dropped purely by this cap get no note when the box
/// can show all 100.
const MAX_ROWS: usize = 100;

/// Depth indent per tree level, in body advances (painted) / spaces (`listing_text`); three
/// reads as a tree without pushing a deep path off the right edge.
const INDENT_SPACES: i32 = 3;

/// Icon cell width in body advances; fixed so every row name starts at the same column
/// regardless of the glyph's own advance. Added to `ICON_TEXT_GAP_ADVANCES` for the icon run
/// width and the name's left offset (`icon_cell` in `build_page`, `cell` in `header_runs`).
const ICON_CELL_ADVANCES: i32 = 2;

/// Gap after the icon cell in body advances, so a glyph filling the cell does not touch the name.
const ICON_TEXT_GAP_ADVANCES: i32 = 1;

/// Gap between the widest row name and the size column, in body advances; reserved in both
/// `widest_row` and `name_room` so name cutting never eats into the size column.
const SIZE_GAP_ADVANCES: i32 = 3;

/// Type level for the header text and its archive icon (same level, so baselines align without
/// nudging); row icons use `BODY_LEVEL` beside row names.
const HEADER_LEVEL: u8 = 3;

/// Hairline under the header: `RULE_PIXELS` thick, with `RULE_GAP_PIXELS` scaled above and below.
const RULE_PIXELS: i32 = 1;
const RULE_GAP_PIXELS: i32 = 5;

/// Minimum content width in body advances, so an archive of two short names still gets a
/// card-like window; floors `content_width` in `build_page`.
const MIN_CONTENT_ADVANCES: i32 = 16;

/// Windows icon faces, newest first (`Segoe Fluent Icons` on Windows 11, `Segoe MDL2 Assets` on
/// Windows 10); `detect_icon_face` picks the first installed. All `ICON_*` code points below
/// exist in both faces — re-check both fonts before changing a glyph.
const ICON_FACES: [&str; 2] = ["Segoe Fluent Icons", "Segoe MDL2 Assets"];

/// Row/header icon code points (Segoe icon-font PUA); each must exist in both `ICON_FACES`.
const ICON_ARCHIVE: char = '\u{E7B8}';
const ICON_FOLDER: char = '\u{E8B7}';
const ICON_FILE: char = '\u{E8A5}';
const ICON_IMAGE: char = '\u{E91B}';
const ICON_VIDEO: char = '\u{E714}';
const ICON_AUDIO: char = '\u{E8D6}';
const ICON_CODE: char = '\u{E943}';
const ICON_PDF: char = '\u{E9F9}';

/// Preview inputs, passed in by the caller rather than read from config here so layout and
/// paint see the same intent; built by
/// `src/ui/preview_window/media_data.rs::current_archive_options`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct ArchivePreviewOptions {
    pub(crate) theme: TextTheme,
    /// Tray `Text → Font Size` percentage; UNIT: percent, anchored to screen height like a text
    /// page (`src/text/text_paint.rs::TextMetrics::for_screen_height`).
    pub(crate) font_scale_percent: u32,
}

/// Box the page wants for `path`, clamped to `max_width`/`max_height` by `build_page`.
/// CONTRACT: returns `(page.width, page.height)`; `None` if listing, theme, or memory DC fails.
pub(crate) fn measure(
    path: &Path,
    max_width: u32,
    max_height: u32,
    screen_height: u32,
    options: ArchivePreviewOptions,
) -> Option<(u32, u32)> {
    let listing = archive_listing::listing_for(path, None)?;
    let theme = text_theme::loaded(options.theme)?;
    let name = file_name(path);

    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }
    let result = TextMetrics::for_screen_height(dc, screen_height, options.font_scale_percent)
        .map(|metrics| build_page(&listing, &name, theme, &metrics, max_width, max_height))
        .map(|page| (page.width, page.height));
    unsafe {
        let _ = DeleteDC(dc);
    }

    result
}

/// Paints `path`'s page into a `width` x `height` `DibSurface`.
/// CONTRACT: returns `(BGRA opaque pixels, width, height)`; `DibSurface::pixels` forces alpha 255.
pub(crate) fn render(
    path: &Path,
    width: u32,
    height: u32,
    screen_height: u32,
    options: ArchivePreviewOptions,
) -> Option<(Vec<u8>, u32, u32)> {
    let listing = archive_listing::listing_for(path, None)?;
    let theme = text_theme::loaded(options.theme)?;
    let name = file_name(path);

    let surface = DibSurface::create(width, height)?;
    let metrics =
        TextMetrics::for_screen_height(surface.dc, screen_height, options.font_scale_percent)?;
    let page = build_page(&listing, &name, theme, &metrics, width, height);
    paint(&surface, &page, theme, metrics.scale);

    Some((surface.pixels(), surface.width, surface.height))
}

/// Archive listing as plain text: header line, blank separator, one line per `Tree::every_row`
/// (uncapped, unlike the hover card's `MAX_ROWS`), then `note_text` when the listing is capped,
/// truncated, encrypted, or empty.
///
/// Source for a pinned archive's text page: the pinned arm of
/// `src/ui/preview_window/load.rs::load_archive_preview` registers this via
/// `src/text/text_preview/document.rs::register_listing_text`, so the pin gets the text page's
/// scrollbar, selection, caret, and find bar.
///
/// CONTRACT: same words as `build_page` — `header_parts` text, row indent (`INDENT_SPACES`),
/// row glyph + two spaces when `icon_face()` is `Some`, row name, `ENCRYPTED_MARK`, and two
/// spaces + `format_size` for files only; header gets `ICON_ARCHIVE` + two spaces under the same
/// condition (no icon face -> no glyph in either page or text). Nothing is cut to a box: the
/// text page wraps long lines and copy takes the whole line.
pub(crate) fn listing_text(path: &Path) -> Option<String> {
    let listing = archive_listing::listing_for(path, None)?;
    let name = file_name(path);

    let tree = Tree::build(&listing.entries);
    let (files, folders) = tree.counts();

    // Glyphs mirror the painted page: `ICON_ARCHIVE` + two spaces before the header, then
    // `icon_glyph` + two spaces before each row name — only when `icon_face()` is `Some`, the
    // same condition `build_page` / `header_runs` use.
    let glyphs = icon_face().is_some();
    let mut header: String = header_parts(&listing, &name, files, folders)
        .iter()
        .map(|part| part.text.as_str())
        .collect();
    if glyphs {
        header = format!("{ICON_ARCHIVE}  {header}");
    }
    // Blank line stands in for the painted hairline rule under the header (`PageLine { rule }`).
    let mut lines: Vec<String> = vec![header, String::new()];

    for row in tree.every_row() {
        let mut line = " ".repeat(INDENT_SPACES as usize * row.depth);
        if glyphs {
            line.push(icon_glyph(row.is_dir, &row.name));
            line.push_str("  ");
        }
        line.push_str(&row.name);
        if row.encrypted {
            line.push_str(ENCRYPTED_MARK);
        }
        if !row.is_dir {
            line.push_str("  ");
            line.push_str(&format_size(row.size));
        }
        lines.push(line);
    }

    // Listing-level note only; rows past `MAX_ROWS` were already emitted above by `every_row`.
    // `hidden = 0` selects the floor wording for capped/truncated listings; `note_text` priority
    // is encrypted_headers -> empty -> scan_capped/read_truncated -> hidden count.
    if listing.scan_capped
        || listing.read_truncated
        || listing.encrypted_headers
        || listing.entries.is_empty()
    {
        lines.push(note_text(&listing, 0));
    }

    Some(lines.join("\n"))
}

fn file_name(path: &Path) -> String {
    path.file_name()
        .map(|name| name.to_string_lossy().to_string())
        .unwrap_or_default()
}

// ----------------------------------------------------------------------- tree

/// One tree entry, or a directory implied by a nested entry path.
struct Node {
    name: String,
    is_dir: bool,
    size: u64,
    encrypted: bool,
    children: Vec<usize>,
}

/// Tree arena: `nodes[0]` is the synthetic root; children hold indices into `nodes`.
struct Tree {
    nodes: Vec<Node>,
}

impl Tree {
    /// Build the tree from entry paths; missing parent directories are synthesized so
    /// `docs/report.pdf` works without a `docs/` entry, and header folder counts reflect the tree
    /// (a file manager's view), not raw archive entries.
    ///
    /// CONTRACT: segments split on '/', empty segments skipped; an empty path is skipped. File
    /// leaves record `size`/`encrypted`; folder rows always report 0/false.
    fn build(entries: &[ArchiveEntry]) -> Self {
        use std::collections::HashMap;

        let mut tree = Self {
            nodes: vec![Node {
                name: String::new(),
                is_dir: true,
                size: 0,
                encrypted: false,
                children: Vec::new(),
            }],
        };
        let mut index: HashMap<(usize, String), usize> = HashMap::new();

        for entry in entries {
            let segments: Vec<&str> = entry
                .name
                .split('/')
                .filter(|segment| !segment.is_empty())
                .collect();
            if segments.is_empty() {
                continue;
            }

            let mut parent = 0usize;
            for (position, segment) in segments.iter().enumerate() {
                let last = position + 1 == segments.len();
                let node = match index.get(&(parent, (*segment).to_string())).copied() {
                    Some(node) => node,
                    None => {
                        tree.nodes.push(Node {
                            name: (*segment).to_string(),
                            is_dir: true,
                            size: 0,
                            encrypted: false,
                            children: Vec::new(),
                        });
                        let node = tree.nodes.len() - 1;
                        tree.nodes[parent].children.push(node);
                        index.insert((parent, (*segment).to_string()), node);
                        node
                    }
                };

                if last && !entry.is_dir {
                    // Same path seen as file and folder: if this node already has children,
                    // keep it a folder (folder wins); otherwise the file entry overwrites the
                    // leaf fields.
                    if tree.nodes[node].is_dir && !tree.nodes[node].children.is_empty() {
                        break;
                    }
                    let node = &mut tree.nodes[node];
                    node.is_dir = false;
                    node.size = entry.size;
                    node.encrypted = entry.encrypted;
                } else if !last {
                    // Non-final segment: force folder even if a file entry for the same name
                    // came first.
                    tree.nodes[node].is_dir = true;
                }

                parent = node;
            }
        }

        tree.sort_children(0);
        tree
    }

    /// Sort children recursively: folders before files, then `natural_order` (case-insensitive,
    /// digit runs numeric: `report2` before `report10`).
    fn sort_children(&mut self, index: usize) {
        let children = self.nodes[index].children.clone();
        for child in &children {
            self.sort_children(*child);
        }

        let nodes = &self.nodes;
        let mut children = children;
        children.sort_by(|left, right| {
            let left = &nodes[*left];
            let right = &nodes[*right];
            right
                .is_dir
                .cmp(&left.is_dir)
                .then_with(|| natural_order(&left.name, &right.name))
        });
        self.nodes[index].children = children;
    }

    /// Count `(files, folders)` over `nodes[1..]`; synthetic root at index 0 excluded.
    fn counts(&self) -> (usize, usize) {
        let mut files = 0usize;
        let mut folders = 0usize;
        for node in self.nodes.iter().skip(1) {
            if node.is_dir {
                folders += 1;
            } else {
                files += 1;
            }
        }

        (files, folders)
    }

    /// Hover-card rows: depth-first walk from the root, capped at `MAX_ROWS`; single-child folder
    /// chains collapse via `push_chain`.
    fn rows(&self) -> Vec<TreeRow> {
        self.rows_up_to(MAX_ROWS)
    }

    /// All rows (`rows_up_to(usize::MAX)`) for `listing_text`: a pinned archive's text page
    /// keeps entries past the hover card's `MAX_ROWS` cap.
    fn every_row(&self) -> Vec<TreeRow> {
        self.rows_up_to(usize::MAX)
    }

    fn rows_up_to(&self, limit: usize) -> Vec<TreeRow> {
        let mut rows = Vec::new();
        self.walk(0, 0, limit, &mut rows);

        rows
    }

    fn walk(&self, index: usize, depth: usize, limit: usize, rows: &mut Vec<TreeRow>) {
        for child in self.nodes[index].children.clone() {
            if rows.len() >= limit {
                return;
            }

            if self.nodes[child].is_dir {
                let end = self.push_chain(child, depth, rows);
                self.walk(end, depth + 1, limit, rows);
            } else {
                let node = &self.nodes[child];
                rows.push(TreeRow {
                    depth,
                    name: node.name.clone(),
                    is_dir: false,
                    size: node.size,
                    encrypted: node.encrypted,
                    covers: 1,
                });
            }
        }
    }

    /// Emit one row for a folder and its single-child folder chain (`a/b/c/` collapsed into one
    /// row; `covers` = collapsed node count). Returns the deepest folder index so `walk` descends
    /// its children at `depth + 1`. Chain stops when the sole child is a file, or on 0/2+ children.
    fn push_chain(&self, start: usize, depth: usize, rows: &mut Vec<TreeRow>) -> usize {
        let mut index = start;
        let mut name = self.nodes[index].name.clone();
        let mut covers = 1usize;

        loop {
            let node = &self.nodes[index];
            let [only] = node.children[..] else {
                break;
            };
            if !self.nodes[only].is_dir {
                break;
            }

            name.push('/');
            name.push_str(&self.nodes[only].name);
            index = only;
            covers += 1;
        }

        rows.push(TreeRow {
            depth,
            name,
            is_dir: true,
            size: 0,
            encrypted: false,
            covers,
        });

        index
    }
}

/// One drawn row of the tree.
struct TreeRow {
    depth: usize,
    name: String,
    is_dir: bool,
    size: u64,
    /// Whether the file entry behind this row needs a password to be read; always false for
    /// folder rows (container-level encryption is `Listing::encrypted_headers`, not a row).
    encrypted: bool,
    /// Tree nodes this row represents: >1 where `push_chain` collapsed a single-child folder
    /// chain.
    covers: usize,
}

/// Mark appended beside a row name for an encrypted file entry; kept inline rather than in a
/// column because encryption is rare and applies to the name.
const ENCRYPTED_MARK: &str = " (encrypted)";

/// Human list order: case-insensitive, ASCII digit runs compared numerically (`report2` before
/// `report10`). Numeric ties break on raw digit-run length (leading zeros sort after), then on
/// remaining length.
fn natural_order(left: &str, right: &str) -> std::cmp::Ordering {
    use std::cmp::Ordering;

    let left: Vec<char> = left.to_lowercase().chars().collect();
    let right: Vec<char> = right.to_lowercase().chars().collect();
    let (mut l, mut r) = (0usize, 0usize);

    while l < left.len() && r < right.len() {
        if left[l].is_ascii_digit() && right[r].is_ascii_digit() {
            let mut l_end = l;
            while l_end < left.len() && left[l_end].is_ascii_digit() {
                l_end += 1;
            }
            let mut r_end = r;
            while r_end < right.len() && right[r_end].is_ascii_digit() {
                r_end += 1;
            }

            let l_number: String = left[l..l_end].iter().collect();
            let r_number: String = right[r..r_end].iter().collect();
            let l_value = l_number.trim_start_matches('0');
            let r_value = r_number.trim_start_matches('0');
            let ordering = l_value
                .len()
                .cmp(&r_value.len())
                .then_with(|| l_value.cmp(r_value))
                .then_with(|| l_number.len().cmp(&r_number.len()));
            if ordering != Ordering::Equal {
                return ordering;
            }

            l = l_end;
            r = r_end;
            continue;
        }

        let ordering = left[l].cmp(&right[r]);
        if ordering != Ordering::Equal {
            return ordering;
        }
        l += 1;
        r += 1;
    }

    (left.len() - l).cmp(&(right.len() - r))
}

// ----------------------------------------------------------------------- page

/// One run of the painted page: text at `x`, in one `TextStyle`.
///
/// CONTRACT: `width` is measured via `text_width` -> `text_paint::run_width` (non-ASCII fallback
/// advances, not char count), and `paint` clips each run to exactly `x..x + width`, so GDI's
/// layout matches the measurement. Row names are cut by `cut_to_width` before becoming a run.
struct PageRun {
    text: String,
    x: i32,
    width: i32,
    style: TextStyle,
}

/// One page line, or the hairline rule under the header (`rule == true`).
struct PageLine {
    runs: Vec<PageRun>,
    top: i32,
    height: i32,
    rule: bool,
}

/// Built page: lines plus measured `width`/`height` and `padding`.
/// INVARIANT: `width` is clamped to `box_width.max(1)`; `height` is content height
/// (`top + padding`) capped at box height, or 1 for the too-short empty page.
struct Page {
    lines: Vec<PageLine>,
    width: u32,
    height: u32,
    padding: i32,
}

/// Entries the page's note counts as hidden: everything the tree holds (`total_entries`, uncapped
/// — includes rows `Tree::rows` dropped past `MAX_ROWS`) minus the `covers` of the first `shown`
/// rows. An unshown row's entries are counted once here (its `covers`), never again as an extra
/// row count.
fn hidden_entries(rows: &[TreeRow], shown: usize, total_entries: usize) -> usize {
    let covered: usize = rows.iter().take(shown).map(|row| row.covers).sum();
    total_entries.saturating_sub(covered)
}

fn build_page(
    listing: &Listing,
    name: &str,
    theme: &LoadedTheme,
    metrics: &TextMetrics,
    box_width: u32,
    box_height: u32,
) -> Page {
    let body_advance = metrics.advance[BODY_LEVEL as usize].max(1);
    let body_height = metrics.line_height[BODY_LEVEL as usize];
    let header_height = metrics.line_height[HEADER_LEVEL as usize];
    let padding = metrics.padding;
    let gap = body_advance * SIZE_GAP_ADVANCES;
    let icon_cell = body_advance * (ICON_CELL_ADVANCES + ICON_TEXT_GAP_ADVANCES);
    let indent = body_advance * INDENT_SPACES;
    let scale = metrics.scale;

    // Name style doubles as the measurement style: a CJK glyph the face lacks is drawn from the
    // system fallback font at its own advance (`text_width`), so layout must measure with this
    // style, not char count.
    let name_style = |bold: bool| {
        let mut style = plain_style(BODY_LEVEL);
        style.foreground = rgb(theme.foreground());
        style.bold = bold;
        style
    };
    let size_style = {
        let mut style = plain_style(BODY_LEVEL);
        style.foreground = blend(rgb(theme.foreground()), rgb(theme.background()), 0.45);
        style
    };

    let page_color = rgb(theme.background());
    let foreground = rgb(theme.foreground());
    let muted = blend(foreground, page_color, 0.45);

    let tree = Tree::build(&listing.entries);
    let rows = tree.rows();
    let (files, folders) = tree.counts();

    // Size column: widest `format_size` among the capped `rows`, floored at the "size" label
    // width, so name cutting gives way first and the size run is never cut.
    let size_column = rows
        .iter()
        .filter(|row| !row.is_dir)
        .map(|row| text_width(&size_style, &format_size(row.size), body_advance, scale))
        .max()
        .unwrap_or(body_advance * 3)
        .max(text_width(&size_style, "size", body_advance, scale));

    // Desired width: max of header width and widest row, plus padding, floored at
    // `MIN_CONTENT_ADVANCES` body advances and clamped to `box_width.max(1)`.
    let header = header_runs(listing, name, files, folders, metrics, foreground, muted);
    let header_width: i32 = header
        .iter()
        .map(|run| run.x + run.width)
        .max()
        .unwrap_or(0)
        - header.first().map_or(0, |run| run.x);
    let widest_row = rows
        .iter()
        .map(|row| {
            indent * row.depth as i32
                + icon_cell
                + text_width(&name_style(row.is_dir), &row.name, body_advance, scale)
                + gap
                + if row.is_dir { 0 } else { size_column }
        })
        .max()
        .unwrap_or(0);

    let content_width = header_width
        .max(widest_row)
        .max(body_advance * MIN_CONTENT_ADVANCES);
    let width = (content_width + padding * 2).clamp(1, box_width.max(1) as i32) as u32;

    // Row capacity under header + rule: reserve one body line for the note when rows exceed
    // `fits`, or the listing is capped/truncated/encrypted, or entries are empty.
    let rule_height =
        scaled(RULE_PIXELS, metrics.scale) + scaled(RULE_GAP_PIXELS, metrics.scale) * 2;
    let body_top = padding + header_height + rule_height;
    let room = box_height as i32 - body_top - padding;
    // GOTCHA: box too short for header + rule + one body line -> empty `Page` (no lines at all)
    // at the computed width and height 1; callers must tolerate a blank frame.
    if room < body_height {
        return Page {
            lines: Vec::new(),
            width,
            height: 1,
            padding,
        };
    }

    let fits = (room / body_height) as usize;
    let listing_capped = listing.scan_capped || listing.read_truncated || listing.encrypted_headers;
    let note_needed = rows.len() > fits || listing_capped || listing.entries.is_empty();
    let capacity = if note_needed {
        ((room - body_height) / body_height).max(0) as usize
    } else {
        fits
    };

    // `total_entries` is every entry the tree holds (`files + folders`, uncapped: rows dropped
    // past `MAX_ROWS` are included); `hidden` is what the first `shown` rows do not cover. Unshown
    // rows count once through their own `covers` in this subtraction, never again as a row count.
    let shown = rows.len().min(capacity);
    let hidden = hidden_entries(&rows, shown, files + folders);

    let content_right = width as i32 - padding;
    let name_room = content_right - size_column - gap;

    let mut lines = Vec::new();
    let mut top = padding;

    lines.push(PageLine {
        runs: header,
        top,
        height: header_height,
        rule: false,
    });
    top += header_height + scaled(RULE_GAP_PIXELS, metrics.scale);
    lines.push(PageLine {
        runs: Vec::new(),
        top,
        height: scaled(RULE_PIXELS, metrics.scale),
        rule: true,
    });
    top += scaled(RULE_PIXELS, metrics.scale) + scaled(RULE_GAP_PIXELS, metrics.scale);

    let face = icon_face();

    for row in rows.iter().take(shown) {
        let left = padding + indent * row.depth as i32;
        let mut runs = Vec::new();

        if let Some(face) = face {
            let mut icon_style = plain_style(BODY_LEVEL);
            icon_style.face = face;
            icon_style.foreground = muted;
            runs.push(PageRun {
                text: icon_glyph(row.is_dir, &row.name).to_string(),
                x: left,
                width: icon_cell,
                style: icon_style,
            });
        }

        let name_left = left + if face.is_some() { icon_cell } else { 0 };
        let name_style = name_style(row.is_dir);

        // Encrypted mark: reserve its measured width from the name room first, so a long name is
        // cut before the mark and never hides it (the mark's fact is not in the name).
        let mark = if row.encrypted { ENCRYPTED_MARK } else { "" };
        let room = name_room - name_left - text_width(&name_style, mark, body_advance, scale);
        let name = cut_to_width(&name_style, &row.name, room, body_advance, scale);
        let name_width = text_width(&name_style, &name, body_advance, scale);
        runs.push(PageRun {
            text: name,
            x: name_left,
            width: name_width,
            style: name_style,
        });

        if !mark.is_empty() {
            runs.push(PageRun {
                text: mark.to_string(),
                x: name_left + name_width,
                width: text_width(&size_style, mark, body_advance, scale),
                style: size_style,
            });
        }

        if !row.is_dir {
            let size = format_size(row.size);
            runs.push(PageRun {
                x: content_right - size_column,
                width: size_column.max(text_width(&size_style, &size, body_advance, scale)),
                text: size,
                style: size_style,
            });
        }

        lines.push(PageLine {
            runs,
            top,
            height: body_height,
            rule: false,
        });
        top += body_height;
    }

    if note_needed {
        let note = note_text(listing, hidden);
        lines.push(PageLine {
            runs: vec![PageRun {
                x: padding,
                width: text_width(&size_style, &note, body_advance, scale),
                text: note,
                style: size_style,
            }],
            top,
            height: body_height,
            rule: false,
        });
        top += body_height;
    }

    Page {
        lines,
        width,
        height: box_height.min((top + padding) as u32).max(1),
        padding,
    }
}

/// Painted header line: archive icon cell (text empty unless `icon_face()` is `Some`) followed
/// by one `PageRun` per `HeaderPart`, measured at `HEADER_LEVEL`.
fn header_runs(
    listing: &Listing,
    name: &str,
    files: usize,
    folders: usize,
    metrics: &TextMetrics,
    foreground: [u8; 3],
    muted: [u8; 3],
) -> Vec<PageRun> {
    let advance = metrics.advance[HEADER_LEVEL as usize].max(1);
    let body_advance = metrics.advance[BODY_LEVEL as usize].max(1);
    let cell = body_advance * (ICON_CELL_ADVANCES + ICON_TEXT_GAP_ADVANCES);

    let mut runs = Vec::new();
    let mut x = metrics.padding;

    let mut icon_style = plain_style(HEADER_LEVEL);
    icon_style.foreground = muted;
    if let Some(face) = icon_face() {
        icon_style.face = face;
    }
    runs.push(PageRun {
        text: if icon_style.face.is_empty() {
            String::new()
        } else {
            ICON_ARCHIVE.to_string()
        },
        x,
        width: cell,
        style: icon_style,
    });
    x += cell;

    let scale = metrics.scale;
    for part in header_parts(listing, name, files, folders) {
        let mut style = plain_style(HEADER_LEVEL);
        style.bold = part.bold;
        style.foreground = if part.muted { muted } else { foreground };
        // Measure each part (fallback glyph advances included), so a part after a CJK archive
        // name starts after its real ink instead of inside it.
        let width = text_width(&style, &part.text, advance, scale);
        runs.push(PageRun {
            text: part.text,
            x,
            width,
            style,
        });
        x += width;
    }

    runs
}

/// One header piece: text plus bold/muted ink flags.
///
/// Shared model: `header_parts` feeds both `header_runs` (painted) and `listing_text` (plain
/// text), so selectable text is word-for-word what the painted header shows.
struct HeaderPart {
    text: String,
    bold: bool,
    muted: bool,
}

/// Header pieces shared by `header_runs` and `listing_text`: name, file count, folder count,
/// `format_size(total_size)`, then optional muted status pieces separated by `" · "`:
/// packed saving (`packed_total < total_size`), else `on disk` (only when `packed_total` is
/// `None`, e.g. tar, and `file_size < total_size`), encryption state, multi-volume, capped.
fn header_parts(listing: &Listing, name: &str, files: usize, folders: usize) -> Vec<HeaderPart> {
    let part = |text: String, bold: bool, muted: bool| HeaderPart { text, bold, muted };
    let separator = || part(" · ".to_string(), false, true);

    let mut parts = vec![
        part(name.to_string(), true, false),
        separator(),
        part(count_label(files, "file", "files"), false, false),
        separator(),
        part(count_label(folders, "folder", "folders"), false, false),
        separator(),
        part(format_size(listing.total_size), false, false),
    ];

    if let Some(packed) = listing.packed_total {
        let total = listing.total_size;
        if total > 0 && packed < total {
            let saved = 100 - (packed.saturating_mul(100) / total) as u32;
            parts.push(separator());
            parts.push(part(
                format!("{} packed ({saved}% smaller)", format_size(packed)),
                false,
                true,
            ));
        }
    } else if listing.file_size > 0 && listing.file_size < listing.total_size {
        // `packed_total: None` (format has no per-member packed size): fall back to archive
        // `file_size` vs unpacked `total_size`, shown only when the file is smaller.
        parts.push(separator());
        parts.push(part(
            format!("{} on disk", format_size(listing.file_size)),
            false,
            true,
        ));
    }

    if listing.encrypted_headers {
        parts.push(separator());
        parts.push(part("encrypted".to_string(), false, true));
    } else if listing.entries.iter().any(|entry| entry.encrypted) {
        parts.push(separator());
        parts.push(part("some entries encrypted".to_string(), false, true));
    }

    if listing.multi_volume {
        parts.push(separator());
        parts.push(part("first volume of a set".to_string(), false, true));
    }

    if listing.scan_capped || listing.read_truncated {
        parts.push(separator());
        parts.push(part("listing stopped early".to_string(), false, true));
    }

    parts
}

/// Count plus singular/plural noun (`1 folder` / `2 folders`).
fn count_label(count: usize, singular: &str, plural: &str) -> String {
    if count == 1 {
        format!("1 {singular}")
    } else {
        format!("{count} {plural}")
    }
}

/// Note line for an incomplete or empty archive.
/// ORDER: encrypted_headers -> empty -> scan_capped/read_truncated -> hidden count (0 yields "").
/// Capped/truncated counts are a floor (unread entries unknown), so they say "at least".
fn note_text(listing: &Listing, hidden: usize) -> String {
    if listing.encrypted_headers {
        return "… the contents are encrypted (a password is needed to list them)".to_string();
    }
    if listing.entries.is_empty() {
        return "… this archive is empty".to_string();
    }
    if listing.scan_capped || listing.read_truncated {
        // Capped/truncated: unread entries could add more, so report `hidden` as a floor.
        return match hidden {
            0 => "… and more items (the listing stopped early)".to_string(),
            1 => "… and at least 1 more item (the listing stopped early)".to_string(),
            hidden => format!("… and at least {hidden} more items (the listing stopped early)"),
        };
    }

    match hidden {
        0 => String::new(),
        1 => "… and 1 more item".to_string(),
        hidden => format!("… and {hidden} more items"),
    }
}

// -------------------------------------------------------------------- drawing

fn paint(surface: &DibSurface, page: &Page, theme: &LoadedTheme, scale: f32) {
    let page_color = rgb(theme.background());
    let rule_color = blend(page_color, rgb(theme.foreground()), 0.18);

    fill_rect(
        surface,
        RECT {
            left: 0,
            top: 0,
            right: surface.width as i32,
            bottom: surface.height as i32,
        },
        page_color,
    );

    let mut painter = RunPainter::new(surface, scale);
    for line in &page.lines {
        if line.rule {
            fill_rect(
                surface,
                RECT {
                    left: page.padding,
                    top: line.top,
                    right: surface.width as i32 - page.padding,
                    bottom: line.top + line.height.max(1),
                },
                rule_color,
            );
            continue;
        }

        for run in &line.runs {
            painter.draw(
                &run.text,
                run.x,
                RECT {
                    left: run.x,
                    top: line.top,
                    right: run.x + run.width,
                    bottom: line.top + line.height,
                },
                &run.style,
                run.style.foreground,
                page_color,
            );
        }
    }
}

// ----------------------------------------------------------------------- text

/// Run width at `style`, delegating to `text_paint::run_width`: ASCII uses `chars * advance`,
/// non-ASCII measures fallback-font glyph advances via `text_paint::character_advances` (CJK is
/// wider than one Consolas advance).
fn text_width(style: &TextStyle, text: &str, advance: i32, scale: f32) -> i32 {
    crate::text::text_paint::run_width(style, text, advance, scale)
}

/// Cut `text` to `room` px with an ellipsis via `text_paint::fit_to_width` (measured fallback
/// advances, not char count). Returns empty when `room <= 0` or no prefix + ellipsis fits, so an
/// overflowing name is dropped rather than drawn over the size column.
fn cut_to_width(style: &TextStyle, text: &str, room: i32, advance: i32, scale: f32) -> String {
    crate::text::text_paint::fit_to_width(style, text, room, advance, scale)
}

/// Byte count for display: `< 1024` as whole bytes (`512 B`); otherwise binary units (KB/MB/GB/TB),
/// one decimal only when the scaled value is < 10 and not whole (`1.1 MB`), else whole unit
/// (`4 KB`, `47 KB`, `12 MB`).
fn format_size(bytes: u64) -> String {
    const UNITS: [&str; 5] = ["B", "KB", "MB", "GB", "TB"];

    let mut value = bytes as f64;
    let mut unit = 0usize;
    while value >= 1024.0 && unit + 1 < UNITS.len() {
        value /= 1024.0;
        unit += 1;
    }

    if unit == 0 {
        return format!("{bytes} B");
    }

    let rounded = (value * 10.0).round() / 10.0;
    if rounded < 10.0 && rounded.fract() != 0.0 {
        format!("{rounded:.1} {}", UNITS[unit])
    } else {
        format!("{rounded:.0} {}", UNITS[unit])
    }
}

/// Row icon glyph: folders always `ICON_FOLDER`; files by lowercased extension table
/// (image/video/audio/pdf/archive/code), default `ICON_FILE`.
fn icon_glyph(is_dir: bool, name: &str) -> char {
    if is_dir {
        return ICON_FOLDER;
    }

    let extension = name
        .rsplit_once('.')
        .map(|(_, extension)| extension.to_ascii_lowercase())
        .unwrap_or_default();

    match extension.as_str() {
        "png" | "jpg" | "jpeg" | "jfif" | "gif" | "bmp" | "webp" | "tif" | "tiff" | "ico"
        | "svg" | "avif" | "heic" | "psd" | "tga" | "qoi" | "pbm" | "ff" => ICON_IMAGE,
        "mp4" | "mkv" | "avi" | "mov" | "wmv" | "webm" | "flv" | "m4v" | "mpg" | "mpeg" | "ts"
        | "mts" | "m2ts" => ICON_VIDEO,
        "mp3" | "wav" | "flac" | "ogg" | "m4a" | "aac" | "wma" | "opus" | "aiff" => ICON_AUDIO,
        "pdf" => ICON_PDF,
        "zip" | "zipx" | "rar" | "7z" | "tar" | "gz" | "tgz" | "jar" | "apk" | "xpi" | "cbz"
        | "bz2" | "xz" | "zst" | "lz" | "lzma" | "cab" | "iso" => ICON_ARCHIVE,
        "rs" | "c" | "h" | "cpp" | "cxx" | "hpp" | "cs" | "js" | "mjs" | "tsx" | "jsx" | "py"
        | "rb" | "go" | "java" | "kt" | "swift" | "php" | "pl" | "lua" | "sh" | "bash" | "ps1"
        | "bat" | "cmd" | "json" | "xml" | "yml" | "yaml" | "toml" | "ini" | "cfg" | "conf"
        | "html" | "htm" | "css" | "scss" | "sql" | "md" | "markdown" | "diff" | "patch" => {
            ICON_CODE
        }
        _ => ICON_FILE,
    }
}

/// Installed icon face (`ICON_FACES` order), memoized in `ICON_FACE` for the process.
/// Returns `None` when no icon face is installed: callers still render, just without glyphs (a
/// missing face would paint tofu boxes). Also asked by the pinned listing's text page
/// (`src/text/text_preview/document.rs::window_listing`) to style glyph spans in the same face.
pub(crate) fn icon_face() -> Option<&'static str> {
    *ICON_FACE
}

static ICON_FACE: Lazy<Option<&'static str>> = Lazy::new(detect_icon_face);

/// First installed face in `ICON_FACES` order (newest first), via one throwaway memory DC.
fn detect_icon_face() -> Option<&'static str> {
    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }

    let chosen = ICON_FACES.into_iter().find(|face| face_installed(dc, face));

    unsafe {
        let _ = DeleteDC(dc);
    }

    chosen
}

struct FaceSearch<'a> {
    target: &'a str,
    found: bool,
}

// SAFETY: `lparam` is the `&mut FaceSearch` cast in `face_installed`; `EnumFontFamiliesExW`
// calls this synchronously before returning, so the pointer is valid for every call.
// GOTCHA: FONTENUMPROC returns 0 to stop enumeration and non-zero (1) to continue.
unsafe extern "system" fn face_visitor(
    logfont: *const LOGFONTW,
    _metric: *const TEXTMETRICW,
    _font_type: u32,
    lparam: LPARAM,
) -> i32 {
    let search = &mut *(lparam.0 as *mut FaceSearch);
    let face = &(*logfont).lfFaceName;
    let length = face.iter().position(|c| *c == 0).unwrap_or(face.len());
    let name = String::from_utf16_lossy(&face[..length]);

    if name.eq_ignore_ascii_case(search.target) {
        search.found = true;
        return 0;
    }

    1
}

/// Whether `face` is installed: `EnumFontFamiliesExW` with `DEFAULT_CHARSET` on `dc`;
/// `face_visitor` matches `lfFaceName` case-insensitively and stops enumeration when found.
fn face_installed(dc: HDC, face: &str) -> bool {
    let mut search = FaceSearch {
        target: face,
        found: false,
    };
    let logfont = LOGFONTW {
        lfCharSet: windows::Win32::Graphics::Gdi::DEFAULT_CHARSET,
        ..Default::default()
    };

    unsafe {
        EnumFontFamiliesExW(
            dc,
            &logfont,
            Some(face_visitor),
            LPARAM(&mut search as *mut FaceSearch as isize),
            0,
        );
    }

    search.found
}

// ---------------------------------------------------------------------- tests

#[cfg(test)]
mod tests;

/// Unit tests for `hidden_entries` (the archive page's "… and N more items" count), inline here
/// because this file owns the formula; rendering tests stay in `src/text/archive_preview/tests.rs`.
#[cfg(test)]
mod hidden_tests {
    use super::*;
    use crate::readers::archive_listing::ArchiveEntry;

    /// One plain file entry per name; a list of these builds a tree whose rows all have
    /// `covers == 1`.
    fn files(names: &[&str]) -> Vec<ArchiveEntry> {
        names
            .iter()
            .map(|name| ArchiveEntry {
                name: (*name).to_string(),
                size: 10,
                packed: None,
                is_dir: false,
                encrypted: false,
            })
            .collect()
    }

    /// `hidden` counts unshown entries once: a shown row covers its own `covers` (a collapsed
    /// folder chain covers more than one entry) and every entry left outside the shown rows is
    /// counted by `total - covered`, not once more as an unshown row.
    #[test]
    fn hidden_counts_each_unshown_entry_once() {
        let rows = vec![
            TreeRow {
                depth: 0,
                name: "a/b".to_string(),
                is_dir: true,
                size: 0,
                encrypted: false,
                covers: 2,
            },
            TreeRow {
                depth: 0,
                name: "one.txt".to_string(),
                is_dir: false,
                size: 1,
                encrypted: false,
                covers: 1,
            },
            TreeRow {
                depth: 0,
                name: "two.txt".to_string(),
                is_dir: false,
                size: 1,
                encrypted: false,
                covers: 1,
            },
        ];

        assert_eq!(
            hidden_entries(&rows, 1, 4),
            2,
            "the two unshown entries count once each, not once as entries and again as rows"
        );
        assert_eq!(
            hidden_entries(&rows, 3, 4),
            0,
            "every row shown hides nothing"
        );
        assert_eq!(
            hidden_entries(&rows, 0, 4),
            4,
            "no row shown hides every entry"
        );
    }

    /// `total_entries` is the uncapped tree count (`files + folders`): a 150-entry listing whose
    /// hover rows stop at `MAX_ROWS` (100) still reports the entries past the cap as hidden.
    #[test]
    fn hidden_counts_entries_dropped_past_the_row_cap() {
        let names: Vec<String> = (0..150)
            .map(|index| format!("entry{index:03}.txt"))
            .collect();
        let borrowed: Vec<&str> = names.iter().map(String::as_str).collect();
        let tree = Tree::build(&files(&borrowed));
        let (files_count, folders_count) = tree.counts();
        let total_entries = files_count + folders_count;
        let rows = tree.rows();

        assert_eq!(
            total_entries, 150,
            "the tree holds every entry, capped rows or not"
        );
        assert_eq!(
            tree.every_row().len(),
            150,
            "every_row holds all 150 entries"
        );
        assert_eq!(
            rows.len(),
            MAX_ROWS,
            "the hover card still caps its rows at MAX_ROWS"
        );
        assert_eq!(
            hidden_entries(&rows, rows.len(), total_entries),
            150 - MAX_ROWS,
            "entries dropped past MAX_ROWS are hidden, not zero"
        );
        assert_eq!(
            hidden_entries(&rows, 10, total_entries),
            140,
            "ten shown rows leave 140 entries hidden"
        );
    }
}
