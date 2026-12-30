//! Markdown as the document it describes: one walk over `pulldown_cmark` events (CommonMark plus
//! tables, strikethrough and task lists) turning block structure into lines/indent and inline
//! structure into styled runs.
//!
//! WHY one pass: a rendered line's index depends on every block before it and the event stream has
//! no resume state, so `Producer::Markdown` (`src/text/text_preview/document.rs`) must walk the whole
//! text from the start. Only lines in `[keep_from, keep_to)` are kept; counting stops at
//! `MAX_DOC_LINES` (`push_line` sets `hit_line_cap`).

use super::document::{
    highlight_line, DocLine, LineBlock, Span, TextDoc, TextWindow, MAX_DOC_LINES, SYNTAXES,
};
use crate::text::text_paint::{blend, rgb, text_style, TextStyle, BODY_LEVEL};
use crate::text::text_theme::LoadedTheme;
use pulldown_cmark::{CodeBlockKind, Event, Options, Parser, Tag, TagEnd};
use syntect::easy::HighlightLines;

/// Single-pass builder for `walk_markdown`: turns events into `DocLine`s, keeping only the
/// `[keep_from, keep_to)` window (indices counted from the document start) up to `MAX_DOC_LINES`.
///
/// Fenced/indented code text is accumulated in `code_text` (`Event::Text` while `code_block` is
/// `Some`) and highlighted in `end_code_block` with syntect (`SYNTAXES`) using the fence info token
/// as syntax name, falling back to plain text.
struct MarkdownBuilder<'a> {
    theme: &'a LoadedTheme,
    lines: Vec<DocLine>,
    /// Rendered lines emitted so far (frozen at `MAX_DOC_LINES`); line `i` is kept iff `keep_from <= i
    /// < keep_to` (`keep_to` exclusive).
    emitted: usize,
    keep_from: usize,
    keep_to: usize,
    /// Whether the previously emitted line was a blank separator: `blank_line` emits at most one blank
    /// in a row (`emitted > 0 && !last_blank`); a non-empty `flush`/code block clears it, `rule_line`
    /// sets it.
    last_blank: bool,
    current: DocLine,
    inline: Vec<Inline>,
    list_stack: Vec<Option<u64>>,
    quote_depth: usize,
    heading: Option<u8>,
    code_block: Option<Option<String>>,
    code_text: String,
    hit_line_cap: bool,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Inline {
    Emphasis,
    Strong,
    Strike,
    Link,
    Image,
}

impl<'a> MarkdownBuilder<'a> {
    fn new(theme: &'a LoadedTheme, keep_from: usize, keep_to: usize) -> Self {
        Self {
            theme,
            lines: Vec::new(),
            emitted: 0,
            keep_from,
            keep_to,
            last_blank: false,
            current: DocLine::default(),
            inline: Vec::new(),
            list_stack: Vec::new(),
            quote_depth: 0,
            heading: None,
            code_block: None,
            code_text: String::new(),
            hit_line_cap: false,
        }
    }

    /// Inline-code background: theme background blended `0.08` toward foreground.
    fn band(&self) -> [u8; 3] {
        blend(
            rgb(self.theme.background()),
            rgb(self.theme.foreground()),
            0.08,
        )
    }

    fn scope_style(&self, scopes: &[&str], level: u8) -> TextStyle {
        let mut style = text_style(&self.theme.style_for_scopes(scopes), level);
        style.level = level;
        style
    }

    /// Style for the text being written now: block style by precedence — code block (`markup.raw`) >
    /// heading (scopes `markup.heading` + `markup.heading.{raw_level}.markdown`, style level via
    /// `heading_size_level`, bold) > block quote (`markup.quote`) > `source` — then inline flags:
    /// `Strong` bold, `Emphasis` italic, `Strike` strike, `Link` underline + `markup.underline.link`
    /// foreground, `Image` italic.
    fn current_style(&self) -> TextStyle {
        let mut style = if self.code_block.is_some() {
            self.scope_style(&["markup.raw", "markup.raw.block"], BODY_LEVEL)
        } else if let Some(level) = self.heading {
            let level_scopes = format!("markup.heading.{level}.markdown");
            let level = heading_size_level(level);
            let mut style = self.scope_style(&["markup.heading", level_scopes.as_str()], level);
            style.bold = true;
            style
        } else if self.quote_depth > 0 {
            self.scope_style(&["markup.quote"], BODY_LEVEL)
        } else {
            self.scope_style(&["source"], BODY_LEVEL)
        };

        if self.inline.contains(&Inline::Strong) {
            style.bold = true;
        }
        if self.inline.contains(&Inline::Emphasis) {
            style.italic = true;
        }
        if self.inline.contains(&Inline::Strike) {
            style.strike = true;
        }
        if self.inline.contains(&Inline::Link) {
            style.foreground = self
                .scope_style(&["markup.underline.link"], style.level)
                .foreground;
            style.underline = true;
        }
        if self.inline.contains(&Inline::Image) {
            style.italic = true;
        }

        style
    }

    /// Extra left indent in characters: `quote_depth + 2 * list_stack.len()` (saturating `u8` math).
    fn line_indent(&self) -> u8 {
        (self.quote_depth as u8).saturating_add((self.list_stack.len() as u8).saturating_mul(2))
    }

    fn block_kind(&self) -> LineBlock {
        if self.code_block.is_some() {
            LineBlock::Code
        } else if self.quote_depth > 0 {
            LineBlock::Quote
        } else {
            LineBlock::Plain
        }
    }

    /// Append one styled span; empty text is ignored. The first span of a line stamps `current.block`
    /// and `current.indent` from the current builder state (`block_kind()`, `line_indent()`).
    fn write(&mut self, text: &str, style: TextStyle) {
        if text.is_empty() {
            return;
        }
        if self.current.spans.is_empty() {
            self.current.block = self.block_kind();
            self.current.indent = self.line_indent();
        }
        self.current.spans.push(Span {
            text: text.to_string(),
            style,
        });
    }

    /// Push the line in progress. A line with no spans is dropped (resets `current`, leaves `last_blank`
    /// untouched), so tight list items do not collect empty lines; a pushed line clears `last_blank`.
    fn flush(&mut self) {
        if self.current.spans.is_empty() {
            self.current = DocLine::default();
            return;
        }

        let line = std::mem::take(&mut self.current);
        self.push_line(line);
        self.last_blank = false;
    }

    /// Count one rendered line: push iff `keep_from <= emitted < keep_to`; once `emitted >= MAX_DOC_LINES`,
    /// set `hit_line_cap` and drop all later lines (count frozen at cap).
    fn push_line(&mut self, line: DocLine) {
        if self.emitted >= MAX_DOC_LINES {
            self.hit_line_cap = true;
            return;
        }

        if self.emitted >= self.keep_from && self.emitted < self.keep_to {
            self.lines.push(line);
        }
        self.emitted += 1;
    }

    /// Emit one blank separator line between blocks, never two in a row and never at document start
    /// (`emitted == 0 || last_blank` returns early). Sets `last_blank = true` even if the window/cap
    /// dropped the line.
    fn blank_line(&mut self) {
        self.flush();
        if self.emitted == 0 || self.last_blank {
            return;
        }

        self.push_line(DocLine::default());
        self.last_blank = true;
    }

    /// Horizontal rule: `blank_line()`, then an extra empty `DocLine` and `last_blank = true` (a rule
    /// is drawn as a blank gap, not a styled line).
    fn rule_line(&mut self) {
        self.blank_line();
        self.push_line(DocLine::default());
        self.last_blank = true;
    }

    fn item_marker(&mut self) {
        let depth = self.list_stack.len().saturating_sub(1);
        let marker = match self.list_stack.last().copied().flatten() {
            Some(number) => format!("{number}. "),
            None => "• ".to_string(),
        };
        let style = self.scope_style(&["markup.list"], BODY_LEVEL);

        // GOTCHA: after `Tag::Item`'s `flush`, `current.spans` is empty, so the `write` below re-stamps
        // `block`/`indent` from `line_indent()` (`list_stack.len() * 2`) and overwrites the `depth`
        // assignment here; marker lines end up indented one list level deeper than `depth`.
        self.current.indent = (self.quote_depth as u8).saturating_add((depth as u8) * 2);
        self.current.block = self.block_kind();
        self.write(&marker, style);
    }

    fn advance_list(&mut self) {
        if let Some(Some(number)) = self.list_stack.last_mut() {
            *number += 1;
        }
    }

    /// Finish the accumulated code block: split `code_text` on `\n`, drop trailing empty lines, pick
    /// syntax by the fence info token (`find_syntax_by_token`, plain-text fallback), highlight each
    /// line as `LineBlock::Code` at `line_indent() + 1`, and push it. Returns early on `hit_line_cap`.
    /// Sets `last_blank = lines.is_empty()` and resets `current`.
    fn end_code_block(&mut self) {
        let language = self.code_block.take().flatten();
        let code = std::mem::take(&mut self.code_text);
        let mut lines: Vec<String> = code.split('\n').map(|line| line.to_string()).collect();
        while lines.last().map(|line| line.is_empty()).unwrap_or(false) {
            lines.pop();
        }

        let syntax_set = &*SYNTAXES;
        let syntax = language
            .as_deref()
            .and_then(|token| syntax_set.find_syntax_by_token(token))
            .unwrap_or_else(|| syntax_set.find_syntax_plain_text());
        let mut highlighter = HighlightLines::new(syntax, self.theme.theme());
        let indent = self.line_indent().saturating_add(1);

        for line in &lines {
            let styled = DocLine {
                spans: highlight_line(&mut highlighter, line, syntax_set),
                block: LineBlock::Code,
                indent,
            };
            self.push_line(styled);
            if self.hit_line_cap {
                return;
            }
        }

        self.last_blank = lines.is_empty();
        self.current = DocLine::default();
    }

    /// Flush the last line and return the window (`first = keep_from`). Drops trailing empty lines
    /// (document-end padding) unless `hit_line_cap`.
    fn finish(mut self) -> TextWindow {
        self.flush();

        // Drop trailing empty lines (padding at document end), except when `hit_line_cap` stopped the
        // walk early: then a trailing blank may separate content that was cut.
        if !self.hit_line_cap {
            while self
                .lines
                .last()
                .map(|line| line.spans.is_empty())
                .unwrap_or(false)
            {
                self.lines.pop();
            }
        }

        TextWindow {
            first: self.keep_from,
            lines: self.lines,
        }
    }
}

/// Map pulldown heading level (1..=6) to `text_paint::LEVEL_FONT_PIXELS` style level: 1 -> 1, 2 -> 2,
/// 3 -> 3, 4..=6 -> 4.
fn heading_size_level(level: u8) -> u8 {
    match level {
        1 => 1,
        2 => 2,
        3 => 3,
        _ => 4,
    }
}

/// Window `[first, last)` (exclusive `last`) of a rendered Markdown document: runs the full linear
/// walk (`MarkdownBuilder::new(theme, first, last)`) and returns its `TextWindow`.
pub(super) fn window_markdown(
    doc: &TextDoc,
    theme: &LoadedTheme,
    first: usize,
    last: usize,
) -> TextWindow {
    let mut builder = MarkdownBuilder::new(theme, first, last);
    walk_markdown(doc, &mut builder);
    builder.finish()
}

/// Total rendered line count: runs the same walk keeping `[0, usize::MAX)` and returns
/// `finish().lines.len()` (capped at `MAX_DOC_LINES`). Fills `TextDoc`'s `rendered_lines` in
/// `src/text/text_preview/document.rs::build_document` so scroll range and scrollbar count rendered
/// lines, not source lines (a paragraph is one line; block separation adds lines the source lacks).
pub(super) fn rendered_line_count(doc: &TextDoc, theme: &LoadedTheme) -> usize {
    // Keep every line (up to `MAX_DOC_LINES`) and finish like a window does: trailing blank lines are
    // document-end padding, and counting one would leave a blank line to scroll into.
    let mut builder = MarkdownBuilder::new(theme, 0, usize::MAX);
    walk_markdown(doc, &mut builder);
    builder.finish().lines.len()
}

/// Parse `doc.text` with `Options::ENABLE_TABLES | ENABLE_STRIKETHROUGH | ENABLE_TASKLISTS` and drive
/// `builder` through the events (block start/end, inline stack, text, code, breaks, rules, task
/// markers). Unmatched tags are ignored (`_ => {}`).
fn walk_markdown(doc: &TextDoc, builder: &mut MarkdownBuilder<'_>) {
    let options =
        Options::ENABLE_TABLES | Options::ENABLE_STRIKETHROUGH | Options::ENABLE_TASKLISTS;

    for event in Parser::new_ext(&doc.text, options) {
        match event {
            Event::Start(tag) => match tag {
                Tag::Paragraph => {}
                Tag::Heading { level, .. } => builder.heading = Some(level as u8),
                Tag::BlockQuote => {
                    if builder.quote_depth == 0 {
                        builder.blank_line();
                    }
                    builder.quote_depth += 1;
                }
                Tag::CodeBlock(kind) => {
                    builder.blank_line();
                    let language = match kind {
                        CodeBlockKind::Fenced(info) => {
                            let token = info.split_whitespace().next().unwrap_or("").to_string();
                            (!token.is_empty()).then_some(token)
                        }
                        CodeBlockKind::Indented => None,
                    };
                    builder.code_block = Some(language);
                }
                Tag::List(start) => {
                    if builder.list_stack.is_empty() {
                        builder.blank_line();
                    }
                    builder.list_stack.push(start);
                }
                Tag::Item => {
                    builder.flush();
                    builder.item_marker();
                }
                Tag::TableCell => {
                    if !builder.current.spans.is_empty() {
                        let style = builder.current_style();
                        builder.write(" | ", style);
                    }
                }
                Tag::Emphasis => builder.inline.push(Inline::Emphasis),
                Tag::Strong => builder.inline.push(Inline::Strong),
                Tag::Strikethrough => builder.inline.push(Inline::Strike),
                Tag::Link { .. } => builder.inline.push(Inline::Link),
                Tag::Image { .. } => {
                    builder.inline.push(Inline::Image);
                    let style = builder.current_style();
                    builder.write("[", style);
                }
                _ => {}
            },
            Event::End(tag) => match tag {
                TagEnd::Paragraph => builder.flush(),
                TagEnd::Heading(_) => {
                    builder.heading = None;
                    builder.blank_line();
                }
                TagEnd::BlockQuote => {
                    builder.quote_depth = builder.quote_depth.saturating_sub(1);
                    builder.blank_line();
                }
                TagEnd::CodeBlock => builder.end_code_block(),
                TagEnd::List(_) => {
                    builder.list_stack.pop();
                    if builder.list_stack.is_empty() {
                        builder.blank_line();
                    }
                }
                TagEnd::Item => {
                    builder.flush();
                    builder.advance_list();
                }
                TagEnd::Table => builder.blank_line(),
                TagEnd::TableRow => builder.flush(),
                TagEnd::Emphasis => builder.inline.retain(|item| *item != Inline::Emphasis),
                TagEnd::Strong => builder.inline.retain(|item| *item != Inline::Strong),
                TagEnd::Strikethrough => builder.inline.retain(|item| *item != Inline::Strike),
                TagEnd::Link => builder.inline.retain(|item| *item != Inline::Link),
                TagEnd::Image => {
                    builder.inline.retain(|item| *item != Inline::Image);
                    let style = builder.current_style();
                    builder.write("]", style);
                }
                _ => {}
            },
            Event::Text(text) => {
                if builder.code_block.is_some() {
                    builder.code_text.push_str(&text);
                } else {
                    let style = builder.current_style();
                    builder.write(&text, style);
                }
            }
            Event::Code(text) => {
                let mut style =
                    builder.scope_style(&["markup.inline.raw", "markup.raw.inline"], BODY_LEVEL);
                style.background = Some(builder.band());
                builder.write(&text, style);
            }
            Event::SoftBreak => {
                let style = builder.current_style();
                builder.write(" ", style);
            }
            Event::HardBreak => builder.flush(),
            Event::Rule => builder.rule_line(),
            Event::TaskListMarker(checked) => {
                let marker = if checked { "[x] " } else { "[ ] " };
                let style = builder.scope_style(&["markup.list"], BODY_LEVEL);
                builder.write(marker, style);
            }
            _ => {}
        }
    }
}
