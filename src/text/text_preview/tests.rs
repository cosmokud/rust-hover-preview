use super::frame::TextFrame;
use super::*;
use crate::config::config::{MarkdownMode, TextTheme};
use crate::text::text_paint::luminance;
use std::fs;
use std::path::{Path, PathBuf};

/// Per-test fixture/PNG output dir: `COMMANDCODE_SCRATCHPAD` or temp, joined with
/// `text-preview/<label>`, created if missing. Kept on disk so renders can be inspected visually.
fn scratch(label: &str) -> PathBuf {
    let root = std::env::var_os("COMMANDCODE_SCRATCHPAD")
        .map(PathBuf::from)
        .unwrap_or_else(std::env::temp_dir)
        .join("text-preview")
        .join(label);
    fs::create_dir_all(&root).expect("a fixture directory");
    root
}

/// Save a `TextFrame` as `<dir>/<name>.png`: swaps each pixel's bytes 0 and 2 (frame BGRA ->
/// `image` RGBA) and writes `width x height` RGBA8 pixels.
fn write_png(dir: &Path, name: &str, frame: &TextFrame) {
    let mut rgba = frame.pixels.clone();
    for pixel in rgba.as_chunks_mut::<4>().0 {
        pixel.swap(0, 2);
    }
    image::save_buffer(
        dir.join(format!("{name}.png")),
        &rgba,
        frame.width,
        frame.height,
        image::ExtendedColorType::Rgba8,
    )
    .expect("a written picture");
}

/// Smoke test of the text paint path: a `.rs` source page (hover, Light) and a rendered `.md` page
/// (pinned, Dark) at 125% both measure non-empty, render non-zero size, and every pixel has alpha
/// 255 (the frame the compositor gets). PNGs land in `<scratch>/pages/{source-light,markdown-dark}.png`.
#[test]
fn draws_pages_of_text() {
    let dir = scratch("pages");
    let source = dir.join("sample.rs");
    fs::write(
        &source,
        "fn main() {\n    // a comment\n    let answer = 42;\n    println!(\"{answer}\");\n}\n",
    )
    .expect("a source file");

    let markdown = dir.join("sample.md");
    fs::write(
        &markdown,
        "# Heading\n\nSome *emphasis*, a [link](https://example.com), and `code`.\n\n```rust\nlet x = 1;\n```\n",
    )
    .expect("a document");

    for (path, name, full_mode, theme) in [
        (&source, "source-light", false, TextTheme::Light),
        (&markdown, "markdown-dark", true, TextTheme::Dark),
    ] {
        let options = TextPreviewOptions {
            theme,
            markdown_mode: MarkdownMode::Rendered,
            font_scale_percent: 125,
            full_mode,
        };

        let (width, height) =
            measure(path, 1_920, 1_200, SCREEN_HEIGHT, options).expect("a measured page");
        let frame = render_scrolled(path, 0, width, height, SCREEN_HEIGHT, options, None, None)
            .expect("a page");

        assert!(frame.width > 0 && frame.height > 0, "{name}");
        assert!(
            frame
                .pixels
                .as_chunks::<4>()
                .0
                .iter()
                .all(|pixel| pixel[3] == 255),
            "{name} is a page, so every pixel of it is opaque"
        );

        write_png(&dir, name, &frame);
    }
}

/// Screen height tests draw at: `TEXT_FONT_REFERENCE_HEIGHT` (1080 px), the anchor where
/// `TextMetrics::for_screen_height` yields the same scale as the DPI path at 96 DPI (100% -> 1.0;
/// `options()` 125% -> 1.25).
const SCREEN_HEIGHT: u32 = crate::text::text_paint::TEXT_FONT_REFERENCE_HEIGHT;

/// Shared page options: `TextTheme::Light`, `MarkdownMode::Rendered`, font scale 125%,
/// `full_mode: true` (pinned page, gutter on).
fn options() -> TextPreviewOptions {
    TextPreviewOptions {
        theme: TextTheme::Light,
        markdown_mode: MarkdownMode::Rendered,
        font_scale_percent: 125,
        full_mode: true,
    }
}

/// Synthetic single painted line for pointer/selection helpers (one document line,
/// `source = (0, 0)`): 20 px tall, `left = 0`, one run at `x = 0`, no advances, `width = chars * 10`
/// (char `i` spans `[10i, 10i + 10)`).
fn a_line(text: &str) -> Vec<FrameLine> {
    vec![FrameLine {
        top: 0,
        height: 20,
        left: 0,
        runs: vec![FrameRun {
            x: 0,
            width: text.chars().count() as i32 * 10,
            text: text.to_string(),
            advances: None,
        }],
        source: (0, 0),
    }]
}

/// Wrapped rows report document sources: a long document line paints as > 1 `FrameLine` with the
/// same `source.0`, `source.1` strictly increasing across rows, and `position_in` on a tail row's y
/// returns `(doc_line, row.source.1)` rather than a frame row index.
/// XREF: `src/text/text_preview/frame.rs::FrameLine::source`, `position_in`.
#[test]
fn a_wrapped_line_says_which_characters_each_of_its_parts_holds() {
    let dir = scratch("wrapped");
    let source = dir.join("wrapped.txt");
    let long: String = (0..60).map(|n| format!("{n:02} ")).collect();
    fs::write(&source, format!("{long}\nsecond\n")).expect("a written page");

    let frame = render_scrolled(&source, 0, 140, 200, SCREEN_HEIGHT, options(), None, None)
        .expect("a page");

    let wrapped: Vec<&FrameLine> = frame
        .lines
        .iter()
        .filter(|line| line.source.0 == 0)
        .collect();
    assert!(
        wrapped.len() > 1,
        "the line is wider than the box, so it is painted as several lines"
    );
    for pair in wrapped.windows(2) {
        assert!(
            pair[1].source.1 > pair[0].source.1,
            "every part of a wrapped line starts further into the document line than the part above it"
        );
    }

    // x = 0 on the second row's vertical middle: point_in_line clamps to boundary 0 (x is left of
    // the first cell), so position_in returns (doc_line, second.source.1), not the frame row index.
    let second = wrapped[1];
    let y = second.top + second.height / 2;
    assert_eq!(
        position_in(&frame.lines, 0, y),
        (0, second.source.1),
        "a press on a wrapped tail names the character the document has there"
    );
}

/// Leading whitespace is drawn and counted as document characters: first run is `"  "`, the find
/// for `janitor` in `"  janitor a human"` is 1 match, and the marked pixels start at the word run's
/// x (not `nitor a`, shifted right by the indent) and stay inside that word.
/// WHY: `wrap_line` drops a space only at a wrap point; a row starting at its first non-space char
/// offsets every find/caret/selection mark by the indent length.
/// XREF: `src/text/text_preview/layout.rs::wrap_line`, `src/text/text_preview/document.rs::find_all`.
#[test]
fn a_line_keeps_its_indent_and_a_find_lands_on_the_word_it_names() {
    let dir = scratch("indented-find");
    let source = dir.join("indented.txt");
    fs::write(&source, "  janitor a human\n").expect("a written page");

    let options = options();
    let plain =
        render_scrolled(&source, 0, 320, 160, SCREEN_HEIGHT, options, None, None).expect("a page");
    let found = find_all(&source, options, "janitor", false, false);
    assert_eq!(
        found.len(),
        1,
        "the query is found once, past the indent the line begins with"
    );
    let marked = render_scrolled(
        &source,
        0,
        320,
        160,
        SCREEN_HEIGHT,
        options,
        None,
        Some(FindHighlights {
            matches: found,
            current: Some(0),
        }),
    )
    .expect("a page with a find on it");

    let line = plain.lines.first().expect("a painted line");
    assert_eq!(
        line.runs.first().map(|run| run.text.as_str()),
        Some("  "),
        "the indentation is drawn rather than dropped"
    );
    let word = line
        .runs
        .iter()
        .find(|run| run.text.starts_with("janitor"))
        .expect("the word's own run");

    let columns: Vec<i32> = (0..plain.width as i32)
        .filter(|x| {
            (line.top..line.top + line.height).any(|y| {
                frame_pixel(&plain, *x as u32, y as u32)
                    != frame_pixel(&marked, *x as u32, y as u32)
            })
        })
        .collect();
    let first = columns.first().copied().expect("the match is marked");
    let last = columns.last().copied().expect("the match is marked");

    assert_eq!(
        first, word.x,
        "the mark begins on the character the search found, not inside the word"
    );
    assert!(
        last < word.x + word.width,
        "and it ends where the word does rather than running into the text after it"
    );
}

/// `text_of` copies the document's drawn lines, not the frame: long lines come back whole, both
/// ends are cut to the selection's character offsets, lines join with `\r\n`, and a selection
/// reaching past the frame still reaches past it.
/// XREF: `src/text/text_preview/document.rs::text_of`, `text_of_lines`.
#[test]
fn a_copy_is_the_text_the_document_has() {
    let dir = scratch("copy");
    let source = dir.join("copy.txt");
    let long = "the quick brown fox jumps over the lazy dog and then it goes and does it again";
    fs::write(&source, format!("one\n{long}\ntwo\n")).expect("a written page");

    let all = Selection {
        anchor: (0, 0),
        caret: (usize::MAX, usize::MAX),
    };
    assert_eq!(
        text_of(&source, options(), all).as_deref(),
        Some(format!("one\r\n{long}\r\ntwo").as_str()),
        "the whole page is the file's own text, broken where the file breaks it and nowhere else"
    );

    let middle = Selection {
        anchor: (1, 4),
        caret: (1, 9),
    };
    assert_eq!(
        text_of(&source, options(), middle).as_deref(),
        Some("quick"),
        "a selection within a line is cut to the characters it names"
    );

    let across = Selection {
        anchor: (0, 1),
        caret: (2, 3),
    };
    assert_eq!(
        text_of(&source, options(), across).as_deref(),
        Some(format!("ne\r\n{long}\r\ntwo").as_str()),
        "a selection across lines joins them the way Windows does"
    );

    // Selection (0, 0)-(1, 0) covers the line break: text_of_lines takes line 0 whole plus 0 chars
    // of line 1, joined with "\r\n" -> "one\r\n" (pastes back as its own line).
    let line = Selection {
        anchor: (0, 0),
        caret: (1, 0),
    };
    assert_eq!(
        text_of(&source, options(), line).as_deref(),
        Some("one\r\n"),
        "a line taken whole is the line and the break that ends it"
    );

    // `line_in` ends a line selection at (line + 1, 0); the last line of a file with no trailing
    // break has no such line, so `text_of_lines` clamps `end_line > last` to `(last, usize::MAX)`.
    // XREF: `src/text/text_preview/frame.rs::line_in`, `src/text/text_preview/document.rs::text_of_lines`.
    let unbroken = dir.join("unbroken.txt");
    fs::write(&unbroken, "one\ntwo").expect("a written page");
    let last = Selection {
        anchor: (1, 0),
        caret: (2, 0),
    };
    assert_eq!(
        text_of(&unbroken, options(), last).as_deref(),
        Some("two"),
        "the last line of a file with no break at its end is taken to its own end"
    );

    // The 40 px box shows fewer than 3 lines (`frame.visible_lines < 3`): what was copied above is
    // the document's, not the frame's.
    let frame =
        render_scrolled(&source, 0, 120, 40, SCREEN_HEIGHT, options(), None, None).expect("a page");
    assert!(
        frame.visible_lines < 3,
        "the box shows less of the page than the page has, so the copy above came from the document"
    );
}

/// `word_in` takes the run of one `RunKind` around the character cell under the point, not the
/// caret boundary beside it: Word = `is_word_character` (alphanumeric plus `_`), Space =
/// `is_whitespace`, Other = all other chars grouped (`->` is one run).
/// CONTRACT: x past either line end takes the run at that end; empty line / no lines -> `((0, 0), (0, 0))`.
/// XREF: `src/text/text_preview/frame.rs::word_in`, `run_kind`, `is_word_character`.
#[test]
fn a_double_click_takes_the_run_of_the_character_under_the_hand() {
    let lines = a_line("let answer = 42; two_words -> done");
    let word = |character: usize| word_in(&lines, character as i32 * 10 + 5, 10).ordered();

    assert_eq!(
        word(9),
        ((0, 4), (0, 10)),
        "the right half of the last letter of a word still takes that word, not the gap after it"
    );
    assert_eq!(word(0), ((0, 0), (0, 3)), "a word is taken whole");
    assert_eq!(
        word(13),
        ((0, 13), (0, 15)),
        "a number is a word of its own kind"
    );
    assert_eq!(
        word(17),
        ((0, 17), (0, 26)),
        "an underscore is part of the word it is in"
    );
    assert_eq!(
        word(11),
        ((0, 11), (0, 12)),
        "a mark between two gaps is a run of its own"
    );
    assert_eq!(
        word(27),
        ((0, 27), (0, 29)),
        "and marks of one kind are taken together, as `->` is"
    );
    assert_eq!(word(3), ((0, 3), (0, 4)), "a gap is a run of its own");

    assert_eq!(
        word_in(&lines, 400, 10).ordered(),
        ((0, 30), (0, 34)),
        "a point past the end of a line takes the word at that end"
    );
    assert_eq!(
        word_in(&lines, -50, 10).ordered(),
        ((0, 0), (0, 3)),
        "and one before its start takes the word at that end"
    );

    assert_eq!(
        word_in(&a_line(""), 5, 10).ordered(),
        ((0, 0), (0, 0)),
        "a line with nothing on it has no word to take"
    );
    assert_eq!(
        word_in(&[], 5, 10).ordered(),
        ((0, 0), (0, 0)),
        "and neither has a page with no lines"
    );
}

/// `line_in` selects the whole document line of the painted row nearest the point (by row middle):
/// `(doc_line, 0)..(doc_line + 1, 0)` covers every wrapped row of that line; a point between rows
/// picks the nearer row; no rows -> `((0, 0), (0, 0))`.
/// XREF: `src/text/text_preview/frame.rs::line_in`, `nearest_line`.
#[test]
fn a_third_press_takes_the_whole_of_the_line_under_the_hand() {
    let painted = |top: i32, text: &str, source: (usize, usize)| FrameLine {
        top,
        height: 20,
        left: 0,
        runs: vec![FrameRun {
            x: 0,
            width: text.chars().count() as i32 * 10,
            text: text.to_string(),
            advances: None,
        }],
        source,
    };

    assert_eq!(
        line_in(&a_line("hello world"), 10).ordered(),
        ((0, 0), (1, 0)),
        "the line is taken whole, from its first character to the break at its end"
    );

    // Two painted rows sharing source.0 = 0 (one wrapped document line): line_in at y = 30 still
    // selects the whole document line (0, 0)..(1, 0), not just the second row.
    let wrapped = vec![
        painted(0, "hello wor", (0, 0)),
        painted(20, "ld there", (0, 9)),
    ];
    assert_eq!(
        line_in(&wrapped, 30).ordered(),
        ((0, 0), (1, 0)),
        "a line too long for the box is taken whole, tail and all"
    );

    let page = vec![painted(0, "one", (0, 0)), painted(20, "two", (1, 0))];
    assert_eq!(
        line_in(&page, 25).ordered(),
        ((1, 0), (2, 0)),
        "a point between two lines takes the nearer one, which here is the later"
    );
    assert_eq!(
        line_in(&page, 15).ordered(),
        ((0, 0), (1, 0)),
        "and a point nearer the line before takes that one"
    );
    assert_eq!(
        line_in(&[], 10).ordered(),
        ((0, 0), (0, 0)),
        "a page with no lines has no line to take"
    );
}

/// `extend_word_selection` grows the double-press word by whole runs (`word_in` at the drag point):
/// a hand still inside the original word leaves it whole; past its end or before its start it grows
/// from that end to the run reached; a hand in the gap takes only the gap; places compare in
/// `Selection::ordered` document order (line, char), not per painted row.
/// CONTRACT: x/y past a line end take the run at that end; blank line -> `((0, 0), (0, 0))`.
/// XREF: `src/text/text_preview/frame.rs::extend_word_selection`, `word_in`, `position_in`.
#[test]
fn a_drag_after_a_double_click_takes_the_runs_it_reaches_whole() {
    let lines = a_line("one two three");
    // `two`, the way a double press on it takes it.
    let two = word_in(&lines, 55, 10);
    let grown =
        |character: i32| extend_word_selection(&lines, two, character * 10 + 5, 10).ordered();

    assert_eq!(
        grown(5),
        ((0, 4), (0, 7)),
        "a hand still on the word the press took leaves it whole"
    );
    assert_eq!(
        grown(6),
        ((0, 4), (0, 7)),
        "and one on its last letter, where a drag by the character would have cut it down"
    );
    assert_eq!(
        grown(10),
        ((0, 4), (0, 13)),
        "a hand that has reached another word takes the whole of it"
    );
    assert_eq!(
        grown(1),
        ((0, 0), (0, 7)),
        "and one that has gone back before the word takes the word before it whole"
    );
    assert_eq!(
        grown(7),
        ((0, 4), (0, 8)),
        "the gap after the word is taken whole, and the word after it is not"
    );
    assert_eq!(
        extend_word_selection(&lines, two, 400, 10).ordered(),
        ((0, 4), (0, 13)),
        "a hand past the end of the line takes the run at that end"
    );
    assert_eq!(
        extend_word_selection(&lines, two, -50, 10).ordered(),
        ((0, 0), (0, 7)),
        "and one before its start takes the run at that end"
    );

    // Drag onto another document line's row: position_in returns a document place and tuple
    // ordering makes (1, 1) >= (0, 3), so the selection grows from line 0's start to line 1's word
    // end (1, 5).
    let mut page = a_line("two");
    let mut below = a_line("three");
    below[0].top = 20;
    below[0].source = (1, 0);
    page.extend(below);
    assert_eq!(
        extend_word_selection(&page, word_in(&page, 5, 10), 15, 30).ordered(),
        ((0, 0), (1, 5)),
        "a drag onto the line below takes the whole of the word it finds there"
    );

    // Blank synthetic row (one empty run): word_in returns ((0, 0), (0, 0)), so the drag stays
    // ((0, 0), (0, 0)).
    let blank = a_line("");
    assert_eq!(
        extend_word_selection(&blank, word_in(&blank, 5, 10), 5, 10).ordered(),
        ((0, 0), (0, 0)),
        "a drag from a line with nothing on it has nothing to take"
    );
}

/// `find_next` reads the document's drawn lines, not the frame: it searches from
/// `start_char + needle.len()` (just past the selection) to the document end, then wraps from line
/// 0 up to `start_char` of the start line. Needle = selected text (start line only), exact and
/// case-sensitive; empty selection or single occurrence -> `None`.
/// XREF: `src/text/text_preview/document.rs::find_next`.
#[test]
fn a_find_walks_the_document_from_just_after_what_is_selected() {
    let dir = scratch("find");
    let source = dir.join("find.txt");
    fs::write(&source, "alpha beta\ngamma alpha\ndelta alpha\nepsilon\n").expect("a written page");

    let at = |line: usize, from: usize| Selection {
        anchor: (line, from),
        caret: (line, from + 5),
    };

    assert_eq!(
        find_next(&source, options(), at(0, 0)),
        Some(at(1, 6)),
        "the next `alpha` is the one two lines down"
    );
    assert_eq!(
        find_next(&source, options(), at(1, 6)),
        Some(at(2, 6)),
        "and the one after that is the next one again"
    );
    assert_eq!(
        find_next(&source, options(), at(2, 6)),
        Some(at(0, 0)),
        "and from the last of them the document wraps round to the first"
    );
    assert_eq!(
        find_next(
            &source,
            options(),
            Selection {
                anchor: (1, 6),
                caret: (1, 11)
            }
        ),
        Some(at(2, 6)),
        "the occurrence the selection names is where the search starts, not what it finds"
    );
    assert_eq!(
        find_next(
            &source,
            options(),
            Selection {
                anchor: (3, 0),
                caret: (3, 7)
            }
        ),
        None,
        "a word that appears once in the document has no next one, and no page to go to"
    );
    assert_eq!(
        find_next(
            &source,
            options(),
            Selection {
                anchor: (0, 0),
                caret: (0, 0)
            }
        ),
        None,
        "and neither has nothing at all selected, which is nothing to look for"
    );

    // Exact search: `alpha` matches; `amma` occurs once (inside `gamma`) -> no next one.
    assert_eq!(
        find_next(
            &source,
            options(),
            Selection {
                anchor: (0, 0),
                caret: (0, 5)
            }
        ),
        Some(at(1, 6)),
        "`alpha` is looked for as it is written"
    );
    assert_eq!(
        find_next(
            &source,
            options(),
            Selection {
                anchor: (1, 1),
                caret: (1, 5)
            }
        ),
        None,
        "and `amma`, which the document writes once, has no next one"
    );
}

/// `find_all` returns every occurrence of `query` across the drawn lines in reading order, left to
/// right per line without overlap: no match -> `Vec::new()`, empty query -> `Vec::new()`.
/// XREF: `src/text/text_preview/document.rs::find_all`.
#[test]
fn a_search_lists_every_place_the_query_is_found() {
    let dir = scratch("find-all");
    let source = dir.join("find-all.txt");
    fs::write(&source, "alpha beta\ngamma alpha\ndelta alpha\nepsilon\n").expect("a written page");

    let alpha = |line: usize, from: usize| Selection {
        anchor: (line, from),
        caret: (line, from + 5),
    };

    assert_eq!(
        find_all(&source, options(), "alpha", true, false),
        vec![alpha(0, 0), alpha(1, 6), alpha(2, 6)],
        "every occurrence, in the order the document is read"
    );
    assert_eq!(
        find_all(&source, options(), "omega", true, false),
        Vec::new(),
        "a query the document does not hold is nowhere to be found"
    );
    assert_eq!(
        find_all(&source, options(), "", true, false),
        Vec::new(),
        "and an empty query is nothing to look for"
    );
}

/// `find_all(..., case_sensitive, _)`: `"alpha"` over `"Alpha alpha ALPHA"` -> 1 match with
/// `case_sensitive = true`, 3 with `false` regardless of the query's own case (`same_character`
/// compares `char::to_lowercase`).
/// XREF: `src/text/text_preview/document.rs::find_all`, `same_character`.
#[test]
fn a_case_blind_search_matches_a_query_in_any_case() {
    let dir = scratch("find-all-case");
    let source = dir.join("case.txt");
    fs::write(&source, "Alpha alpha ALPHA\n").expect("a written page");

    assert_eq!(
        find_all(&source, options(), "alpha", true, false).len(),
        1,
        "a search that minds case finds the one occurrence written as asked"
    );
    assert_eq!(
        find_all(&source, options(), "alpha", false, false).len(),
        3,
        "and one that does not finds all three"
    );
    assert_eq!(
        find_all(&source, options(), "ALPHA", false, false).len(),
        3,
        "whichever case the query itself is written in"
    );
}

/// `find_all(..., whole_word = true)`: `"cat"` in `"cat concat cat_cat cat."` -> 5 plain matches,
/// 2 whole-word matches (offsets 0 and 19); `_` is a word char so both `cat_cat` hits fail, `.` is
/// not a word char so `cat.` passes.
/// XREF: `src/text/text_preview/document.rs::find_all`, `word_boundaries_hold`.
#[test]
fn a_whole_word_search_takes_only_the_words() {
    let dir = scratch("find-all-word");
    let source = dir.join("words.txt");
    fs::write(&source, "cat concat cat_cat cat.\n").expect("a written page");

    assert_eq!(
        find_all(&source, options(), "cat", true, false).len(),
        5,
        "every occurrence of the letters, wherever they stand"
    );
    assert_eq!(
        find_all(&source, options(), "cat", true, true),
        vec![
            Selection {
                anchor: (0, 0),
                caret: (0, 3),
            },
            Selection {
                anchor: (0, 19),
                caret: (0, 22),
            },
        ],
        "the word alone and the one a full stop ends, and not the three inside longer runs"
    );
}

/// `word_boundaries_hold` asks for a boundary only at an end where the query's first/last char is a
/// word char: `"->"` over `"a->b -> c"` with `whole_word = true` finds both offsets 1 and 5.
/// XREF: `src/text/text_preview/document.rs::find_all`, `word_boundaries_hold`.
#[test]
fn a_whole_word_search_of_punctuation_asks_for_no_boundary_of_its_own() {
    let dir = scratch("find-all-punctuation");
    let source = dir.join("arrows.txt");
    fs::write(&source, "a->b -> c\n").expect("a written page");

    assert_eq!(
        find_all(&source, options(), "->", true, true),
        vec![
            Selection {
                anchor: (0, 1),
                caret: (0, 3),
            },
            Selection {
                anchor: (0, 5),
                caret: (0, 7),
            },
        ],
        "punctuation is not a word, so a query made of it looks for itself wherever it stands"
    );
}

/// `find_all` resumes at `at + needle.len()`, not `at + 1`: `"aa"` in `"aaaa"` -> 2 matches
/// (offsets 0 and 2), not the 3 a char-by-char walk would find.
/// XREF: `src/text/text_preview/document.rs::find_all`.
#[test]
fn a_search_advances_past_each_hit_rather_than_counting_it_twice() {
    let dir = scratch("find-all-overlap");
    let source = dir.join("runs.txt");
    fs::write(&source, "aaaa\n").expect("a written page");

    assert_eq!(
        find_all(&source, options(), "aa", true, false),
        vec![
            Selection {
                anchor: (0, 0),
                caret: (0, 2),
            },
            Selection {
                anchor: (0, 2),
                caret: (0, 4),
            },
        ],
        "`aaaa` holds two `aa`, not the three a character-by-character walk would find"
    );
}

/// `find_all` walks drawn lines 0..=last once with no wrap-around: `"omega"` in
/// `"omega\nbeta\nomega\n"` -> 2 matches (lines 0 and 2), not line 0 again.
/// XREF: `src/text/text_preview/document.rs::find_all`.
#[test]
fn a_search_reads_the_whole_document_and_never_wraps_into_its_first_hit_again() {
    let dir = scratch("find-all-order");
    let source = dir.join("order.txt");
    fs::write(&source, "omega\nbeta\nomega\n").expect("a written page");

    assert_eq!(
        find_all(&source, options(), "omega", true, false),
        vec![
            Selection {
                anchor: (0, 0),
                caret: (0, 5),
            },
            Selection {
                anchor: (2, 0),
                caret: (2, 5),
            },
        ],
        "the last line is read, and the first is not read again after it"
    );
}

/// Raw 4-byte pixel from `frame.pixels`: `DibSurface` layout = BGRA, row-major,
/// `at = (y * width + x) * 4`, returned un-reordered.
fn frame_pixel(frame: &TextFrame, x: u32, y: u32) -> [u8; 4] {
    let at = ((y * frame.width + x) * 4) as usize;
    let pixel = &frame.pixels[at..at + 4];

    [pixel[0], pixel[1], pixel[2], pixel[3]]
}

/// Find marks are painted into the frame pixels (unlike `TextCaret`, composited over the frame): a
/// page with `FindHighlights` differs from the plain page, changing `current` (0 vs 1) changes
/// pixels, and `FindHighlights::default()` (no matches) is pixel-identical to no find.
/// XREF: `src/text/text_preview/frame.rs::FindHighlights`, `src/text/text_preview/layout.rs::paint`.
#[test]
fn a_find_highlights_every_place_and_the_current_one_apart() {
    let dir = scratch("find-highlight");
    let source = dir.join("highlight.txt");
    fs::write(&source, "needle here\nnothing\nneedle again\n").expect("a written page");

    let at = |line: usize, from: usize| Selection {
        anchor: (line, from),
        caret: (line, from + 6),
    };
    let matches = vec![at(0, 0), at(2, 2)];
    let render = |find: Option<FindHighlights>| {
        render_scrolled(&source, 0, 320, 160, SCREEN_HEIGHT, options(), None, find).expect("a page")
    };

    let plain = render(None);
    let first = render(Some(FindHighlights {
        matches: matches.clone(),
        current: Some(0),
    }));
    let second = render(Some(FindHighlights {
        matches,
        current: Some(1),
    }));
    let nothing = render(Some(FindHighlights::default()));

    let differing = |a: &TextFrame, b: &TextFrame| {
        a.pixels
            .iter()
            .zip(&b.pixels)
            .filter(|(a, b)| a != b)
            .count()
    };

    assert!(
        differing(&plain, &first) > 0,
        "the page with a find on it is not the page without one"
    );
    assert!(
        differing(&first, &second) > 0,
        "which match is current is drawn on the page"
    );
    assert_eq!(
        differing(&plain, &nothing),
        0,
        "and a find that found nothing is the page exactly as it was"
    );
}

/// Derived find vs selection bands in both bundled themes (`TextTheme::Light`/`Dark`; both tmThemes
/// leave `selection`/`find_highlight` unset). Found band `find_background` =
/// `blend(page, find_color, 0.75)` is >= 0.10 luminance from selection band `blend(page, fg, 0.25)`;
/// current band `find_color` = `blend(page, fg, 0.65)` is >= 0.03 from found band and farther from
/// the page; `find_ink` glyph contrast against its band is >= 0.20 for find and current.
/// XREF: `src/text/text_preview/layout.rs::paint`, `find_ink`.
#[test]
fn a_find_stands_out_from_the_selection_and_keeps_its_glyphs_readable() {
    let dir = scratch("find-strength");
    let source = dir.join("strength.txt");
    fs::write(&source, "needle here\nneedle again\n").expect("a written page");

    let at = |line: usize| Selection {
        anchor: (line, 0),
        caret: (line, 6),
    };

    // `band(frame, line)` samples the first 6 chars' cells: most frequent BGRA pixel = band color
    // (`pixels[0]`), max |luminance - band luminance| (B/R swapped back) = glyph ink contrast.
    let band = |frame: &TextFrame, line: usize| {
        let line = frame
            .lines
            .iter()
            .find(|painted| painted.source.0 == line)
            .expect("a painted line");
        let run = line.runs.first().expect("a run of text");
        let characters = run.text.chars().count() as i32;
        let right = run.x + 6 * run.width / characters.max(1);

        let mut counts: std::collections::HashMap<[u8; 4], usize> =
            std::collections::HashMap::new();
        for y in line.top..line.top + line.height {
            for x in run.x..right {
                *counts
                    .entry(frame_pixel(frame, x as u32, y as u32))
                    .or_default() += 1;
            }
        }
        let mut pixels: Vec<([u8; 4], usize)> = counts.into_iter().collect();
        pixels.sort_by_key(|(_, count)| std::cmp::Reverse(*count));
        let grey = |pixel: [u8; 4]| luminance([pixel[2], pixel[1], pixel[0]]);
        let background = grey(pixels[0].0);
        let ink = pixels
            .iter()
            .map(|(pixel, _)| (grey(*pixel) - background).abs())
            .max_by(f32::total_cmp)
            .expect("a pixel");

        (background, ink)
    };

    for theme in [TextTheme::Light, TextTheme::Dark] {
        let options = TextPreviewOptions { theme, ..options() };
        let render = |selection, find| {
            render_scrolled(
                &source,
                0,
                320,
                160,
                SCREEN_HEIGHT,
                options,
                selection,
                find,
            )
            .expect("a page")
        };
        let searched = FindHighlights {
            matches: vec![at(0), at(1)],
            current: Some(1),
        };

        let selection = render(Some(at(0)), None);
        let marks = render(None, Some(searched));
        let plain = render(None, None);
        let page = band(&plain, 0).0;
        let (selection_band, _) = band(&selection, 0);
        let (found_band, found_ink) = band(&marks, 0);
        let (current_band, current_ink) = band(&marks, 1);

        assert!(
            (found_band - selection_band).abs() >= 0.10,
            "{theme:?}: a find's band is a real step away from the selection's, not the same wash"
        );
        assert!(
            (current_band - found_band).abs() >= 0.03,
            "{theme:?}: the current match is the colour itself, the rest are a wash of it"
        );
        assert!(
            (current_band - page).abs() > (found_band - page).abs(),
            "{theme:?}: the current match is drawn opaque rather than mixed towards the page"
        );
        for (kind, ink) in [("find", found_ink), ("current", current_ink)] {
            assert!(
                ink >= 0.20,
                "{theme:?}: the glyphs on a {kind} mark stand clear of the band they are drawn on"
            );
        }
    }
}

/// `layout` reserves a left gutter iff `full_mode` (pinned) — for source, plain prose and rendered
/// Markdown alike: `text_column(pinned) > text_column(hover)` for `.rs`, `.txt` and Markdown `Rendered`.
/// WHY: pinned page carries line numbers and is worked in; hover is looked at on the way past.
/// XREF: `src/text/text_preview/layout.rs::layout` (`gutter`), `gutter_width`.
#[test]
fn a_pinned_page_keeps_a_column_for_its_line_numbers_and_a_hover_does_not() {
    let dir = scratch("gutter");
    let source = dir.join("numbered.rs");
    fs::write(
        &source,
        "fn main() {
    let answer = 42;
}
",
    )
    .expect("a source file");

    let prose = dir.join("prose.txt");
    fs::write(
        &prose,
        "a page of prose
with two lines
",
    )
    .expect("a page of prose");

    let document = dir.join("numbered.md");
    fs::write(
        &document,
        "# Heading

A paragraph, and a list:

- one
- two
",
    )
    .expect("a rendered document");

    let pinned = TextPreviewOptions {
        full_mode: true,
        ..options()
    };
    let hover = TextPreviewOptions {
        full_mode: false,
        ..options()
    };

    let text_column = |path: &Path, options: TextPreviewOptions| {
        render_scrolled(path, 0, 400, 300, SCREEN_HEIGHT, options, None, None)
            .expect("a page")
            .lines
            .first()
            .and_then(|line| line.runs.first().map(|run| run.x))
            .expect("a painted line of text")
    };

    for path in [&source, &prose, &document] {
        assert!(
            text_column(path, pinned) > text_column(path, hover),
            "a pinned page keeps a column for its numbers that the same file hovered does not: {}",
            path.display()
        );
    }
}

/// Gutter numbers are drawn once per document line: for a wrapped line (`source.0 = 1`) only the
/// row with `source.1 == 0` has ink in the gutter column, wrapped tails have none, and the next
/// line (`source.0 = 2`) carries its own number.
/// XREF: `src/text/text_preview/layout.rs::paint` (`own_line && source.1 == 0`), `LaidLine::own_line`.
#[test]
fn a_wrapped_line_is_numbered_once() {
    let dir = scratch("gutter-wrap");
    let source = dir.join("wrapped.rs");
    let long = "let value = compute_something(with, arguments, that, run, past, the, edge);";
    fs::write(&source, format!("// a comment\n{long}\n\nfn tail() {{}}\n")).expect("a source file");

    let options = TextPreviewOptions {
        full_mode: true,
        ..options()
    };
    let frame =
        render_scrolled(&source, 0, 200, 400, SCREEN_HEIGHT, options, None, None).expect("a page");

    let column = frame
        .lines
        .first()
        .and_then(|line| line.runs.first().map(|run| run.x))
        .expect("a painted line of text");
    let background = frame_pixel(&frame, 1, 1);
    let ink_in_the_column = |line: &FrameLine| {
        let mut ink = 0;
        for y in line.top..line.top + line.height {
            for x in 0..column {
                if frame_pixel(&frame, x as u32, y as u32) != background {
                    ink += 1;
                }
            }
        }

        ink
    };

    let wrapped: Vec<&FrameLine> = frame
        .lines
        .iter()
        .filter(|line| line.source.0 == 1)
        .collect();
    assert!(
        wrapped.len() > 1,
        "the line is wider than the box, so it is painted as several lines"
    );
    assert!(
        ink_in_the_column(wrapped[0]) > 0,
        "the first of them carries the number of the line"
    );
    for tail in &wrapped[1..] {
        assert_eq!(
            ink_in_the_column(tail),
            0,
            "and a wrapped tail carries none, because the line has one number"
        );
    }

    let next = frame
        .lines
        .iter()
        .find(|line| line.source.0 == 2)
        .expect("the line after the wrapped one");
    assert!(
        ink_in_the_column(next) > 0,
        "the line after it carries its own number"
    );
}

/// `styled_window` clamps `count` to `total_lines - first` before the cache check and build: a
/// 3-line doc asked for 500 returns a 3-line window, and a second identical call returns the same
/// `Arc` (`Arc::ptr_eq`) — a cache hit, not a re-style.
/// WHY: `TextWindow::covers(first, count)` checks `first + lines.len() >= first + count`; an
/// unclamped request never matches the shorter held window, so every call styles again.
/// GOTCHA: hover layout asks for `wanted = (bottom - padding) / min_line_height + 2`
/// (`lay_out_body`), which exceeds a short document's line count, so this is the real request shape.
/// XREF: `src/text/text_preview/document.rs::styled_window`, `TextWindow::covers`,
/// `src/text/text_preview/layout.rs::lay_out_body`.
#[test]
fn a_window_kept_for_a_short_document_answers_a_request_longer_than_it() {
    let dir = scratch("window-cache");
    let source = dir.join("short.txt");
    fs::write(&source, "one\ntwo\nthree\n").expect("a text file");

    let options = options();
    let document = super::document::document(&source, options).expect("a document");
    let theme = crate::text::text_theme::loaded(options.theme).expect("a theme");

    let asked =
        super::document::styled_window(&document.key, &document, theme, 0, 500).expect("a window");
    let asked_again =
        super::document::styled_window(&document.key, &document, theme, 0, 500).expect("a window");

    assert_eq!(
        asked.lines.len(),
        3,
        "a window holds no more lines than the document has"
    );
    assert!(
        std::sync::Arc::ptr_eq(&asked, &asked_again),
        "the same window asked for twice was styled twice: a window of {} lines does not cover a \
         request for 500",
        asked.lines.len()
    );
}

/// Fixture helper: each `&str` becomes one document line (`Vec<String>`) for `moved`.
fn page_of(lines: &[&str]) -> Vec<String> {
    lines.iter().map(|line| line.to_string()).collect()
}

/// `moved` caret semantics over document lines (`Place` = `(line, char_col)`, never painted rows):
/// vertical/screen moves keep the goal column across short lines, char moves cross line ends, the
/// line and document end pairs, clamping past either end with the goal kept, and non-vertical moves
/// clearing the goal to `None`. Tests below pin each of those on `page_of` fixtures.
/// XREF: `src/text/text_preview/caret.rs::moved`, `Motion`.
#[test]
fn a_vertical_move_keeps_the_column_over_a_short_line() {
    let page = page_of(&["abcdefgh", "ab", "abcdefgh"]);

    let (short, goal) = moved(&page, (0, 6), Motion::Down, None);
    assert_eq!(
        short,
        (1, 2),
        "a line too short for the column takes the caret to its own end"
    );
    assert_eq!(goal, Some(6), "and the column it was aiming at is kept");

    let (long, _) = moved(&page, short, Motion::Down, goal);
    assert_eq!(
        long,
        (2, 6),
        "the line below is long enough for the column again, which is the whole of what a goal \
         column is for: `↓` over a short line and `↓` again must not walk the caret to the margin"
    );
}

#[test]
fn a_character_move_crosses_the_end_of_a_line() {
    let page = page_of(&["one", "two"]);

    assert_eq!(
        moved(&page, (0, 3), Motion::Right, None),
        ((1, 0), None),
        "the character after a line's last is the first of the line below"
    );
    assert_eq!(
        moved(&page, (1, 0), Motion::Left, None),
        ((0, 3), None),
        "and the one before a line's first is the last of the line above"
    );
    assert_eq!(
        moved(&page, (0, 0), Motion::Left, None),
        ((0, 0), None),
        "the beginning of the document is as far back as the caret goes"
    );
    assert_eq!(
        moved(&page, (1, 3), Motion::Right, None),
        ((1, 3), None),
        "and its end as far on"
    );
}

#[test]
fn the_two_pairs_of_ends_are_the_line_s_and_the_document_s() {
    let page = page_of(&["one", "two", "three"]);

    assert_eq!(moved(&page, (1, 2), Motion::LineStart, None).0, (1, 0));
    assert_eq!(moved(&page, (1, 0), Motion::LineEnd, None).0, (1, 3));
    assert_eq!(
        moved(&page, (1, 2), Motion::DocumentStart, None).0,
        (0, 0),
        "the document's beginning is the line's begin where the line is the first"
    );
    assert_eq!(
        moved(&page, (1, 2), Motion::DocumentEnd, None).0,
        (2, 5),
        "and its end is the end of the last line, not the line past it"
    );
}

#[test]
fn a_screenful_keeps_the_column_over_the_lines_it_passes() {
    let page: Vec<String> = (0..30)
        .map(|line| format!("line {line:02} of thirty"))
        .collect();

    let (turned, goal) = moved(&page, (0, 6), Motion::ScreenDown(20), None);
    assert_eq!(turned, (20, 6), "a page turned lands twenty lines on");
    assert_eq!(goal, Some(6), "at the column it was standing in");

    assert_eq!(
        moved(&page, turned, Motion::ScreenUp(20), goal).0,
        (0, 6),
        "and a page back is where the page was turned from"
    );
}

#[test]
fn a_move_past_either_end_leaves_the_caret_where_it_is() {
    let page = page_of(&["one", "two"]);

    assert_eq!(
        moved(&page, (0, 1), Motion::Up, None),
        ((0, 1), Some(1)),
        "an up arrow on the first line has nowhere to go"
    );
    assert_eq!(
        moved(&page, (1, 1), Motion::Down, None),
        ((1, 1), Some(1)),
        "and a down arrow on the last"
    );
}

#[test]
fn a_move_that_is_not_vertical_puts_the_goal_column_down() {
    let page = page_of(&["abcdefgh", "ab", "abcdefgh"]);

    assert_eq!(
        moved(&page, (0, 6), Motion::Right, Some(6)),
        ((0, 7), None),
        "a character move leaves the caret where the reader put it, so the next vertical move \
         aims from there rather than from the column a previous run began at"
    );
}

/// `drawn_lines` is bounded and uncoloured: a plain `.txt` (Source markdown mode) of
/// `MAX_DOC_LINES + 500` lines yields exactly `MAX_DOC_LINES` lines, `lines[0] == "line 0"` and the
/// last `"line {MAX_DOC_LINES - 1}"`.
/// WHY: `drawn_text` caps at `scrollable_lines()` = `min(total, MAX_DOC_LINES)` and, when
/// `rendered_lines.is_none()`, slices `TextDoc::line(i)` instead of styling through syntect; both
/// keep per-arrow-key caret moves cheap on long logs.
/// XREF: `src/text/text_preview/document.rs::drawn_lines`, `MAX_DOC_LINES`, `CachedDocument::drawn_text`.
#[test]
fn the_lines_a_caret_reads_are_bounded_and_are_the_files_own() {
    let reach = crate::text::text_preview::document::MAX_DOC_LINES;
    let root = scratch("drawn");
    let path = root.join("a-long-page.txt");
    let text: String = (0..(reach + 500))
        .map(|line| format!("line {line}\n"))
        .collect();
    fs::write(&path, &text).expect("a written page");

    let options = TextPreviewOptions {
        theme: TextTheme::Dark,
        markdown_mode: MarkdownMode::Source,
        font_scale_percent: 100,
        full_mode: true,
    };
    let lines = drawn_lines(&path, options);

    assert_eq!(
        lines.len(),
        reach,
        "a page reads the lines it can reach and no more: the rest is a document no frame can show"
    );
    assert_eq!(
        lines[0], "line 0",
        "and a file nothing renders is its own lines, taken whole"
    );
    assert_eq!(
        lines[reach - 1],
        format!("line {}", reach - 1),
        "to the last line it reaches"
    );
}

/// `render_scrolled_held` with a `PaintedFrame` shifts the on-screen frame instead of repainting:
/// for scroll deltas 0->1, 0->3 and 3->1 (`shifted_frame_count` increments each time), the shifted
/// frame's `lines`, `scrollbar` and every pixel equal a fresh `render_scrolled` at `to`.
/// A changed `selection` disables the shift (`the_shift_of` returns `None`, count unchanged) and
/// the result still equals a fresh paint; the scrollbar thumb is repainted even when it sits
/// inside the damage band because it moves without the text moving.
/// XREF: `src/text/text_preview/frame.rs::PaintedFrame`, `render_scrolled_held`, `the_shift_of`.
#[test]
fn a_page_scrolled_is_the_page_the_frame_after_it_would_have_painted() {
    let dir = scratch("shifted");
    let path = dir.join("scrolled.txt");
    let text: String = (0..400)
        .map(|line| format!("    let value_{line} = compute({line}) * 3;\n"))
        .collect();
    fs::write(&path, &text).expect("a page to scroll");

    let options = TextPreviewOptions {
        full_mode: true,
        ..options()
    };
    let (width, height) = (240, 200);

    fn painted(frame: &TextFrame) -> PaintedFrame<'_> {
        PaintedFrame {
            pixels: &frame.pixels,
            width: frame.width,
            height: frame.height,
            first_line: frame.first_line,
            lines: &frame.lines,
            selection: None,
            find: None,
        }
    }

    // Scroll forward (0->1, 0->3) and back (3->1): the_shift_of handles both move signs; each must
    // hit the shift path and match a fresh paint line-for-line and pixel-for-pixel.
    for (from, to) in [(0usize, 1usize), (0, 3), (3, 1)] {
        let before = render_scrolled(
            &path,
            from,
            width,
            height,
            SCREEN_HEIGHT,
            options,
            None,
            None,
        )
        .expect("a page at the place it is scrolled from");

        let shifted_before = shifted_frame_count();
        let shifted = render_scrolled_held(
            Some(painted(&before)),
            &path,
            to,
            width,
            height,
            SCREEN_HEIGHT,
            options,
            None,
            None,
        )
        .expect("the page moved");
        let fresh = render_scrolled(&path, to, width, height, SCREEN_HEIGHT, options, None, None)
            .expect("the page painted afresh");

        assert!(
            shifted_frame_count() > shifted_before,
            "the frame on screen was moved rather than painted again, {from} to {to}"
        );
        assert_eq!(
            shifted.lines, fresh.lines,
            "the rows land where the page after it puts them, {from} to {to}"
        );
        assert_eq!(
            shifted.scrollbar, fresh.scrollbar,
            "the thumb is drawn where the page after it draws it, {from} to {to}"
        );
        assert_eq!(
            shifted.pixels, fresh.pixels,
            "and every pixel is the pixel that page would have been painted, {from} to {to}"
        );
    }

    // PaintedFrame.selection is None but the new render asks for Some(selected): the_shift_of
    // rejects a selection change, so shifted_frame_count stays put and pixels equal a fresh paint.
    let plain = render_scrolled(&path, 0, width, height, SCREEN_HEIGHT, options, None, None)
        .expect("a page");
    let selected = Selection {
        anchor: (0, 0),
        caret: (2, 8),
    };
    let shifted_before = shifted_frame_count();
    let shifted = render_scrolled_held(
        Some(painted(&plain)),
        &path,
        1,
        width,
        height,
        SCREEN_HEIGHT,
        options,
        Some(selected),
        None,
    )
    .expect("a page with a selection on it");
    let fresh = render_scrolled(
        &path,
        1,
        width,
        height,
        SCREEN_HEIGHT,
        options,
        Some(selected),
        None,
    )
    .expect("the page painted afresh");

    assert_eq!(
        shifted_frame_count(),
        shifted_before,
        "a page whose selection has changed is painted rather than moved"
    );
    assert_eq!(
        shifted.pixels, fresh.pixels,
        "and it is the page it would have been painted as"
    );
}

/// Pinned gutter geometry at screen heights 1080/1620/2160 (125% -> scale 1.25/1.875/2.5):
/// `caret_rect(lines, (0, 0)).left == first run.x == text_column` at every height, and the blank gap
/// between the rightmost number ink and `text_column` grows strictly with scale
/// (`gaps[1] > gaps[0] > 0`, `gaps[2] > gaps[1]`).
/// WHY: `gutter_width` = `digits * advance + gutter_gap`; `gutter_gap` =
/// `scaled(GUTTER_GAP_PIXELS, scale).max(1)`, so the gap follows display scale, not a fixed pixel
/// literal.
/// XREF: `src/text/text_preview/layout.rs::gutter_width`, `gutter_gap`.
#[test]
fn the_caret_of_a_pinned_page_stands_on_the_glyph_it_precedes_at_any_scale() {
    let dir = scratch("gutter-dpi");
    let source = dir.join("scaled.txt");
    let text: String = (0..40)
        .map(|line| format!("line {line} of a page drawn at every scale\n"))
        .collect();
    fs::write(&source, text).expect("a page to draw");

    let options = TextPreviewOptions {
        full_mode: true,
        ..options()
    };

    let room_between_the_numbers_and_the_text = |frame: &TextFrame| {
        let first = frame.lines.first().expect("a painted line");
        let text_column = first.runs.first().expect("a run of text").x;
        let background = frame_pixel(frame, frame.width - 1, frame.height - 1);
        let number_ink: Vec<i32> = (first.top..first.top + first.height)
            .flat_map(|y| (0..text_column).map(move |x| (x, y)))
            .filter(|(x, y)| frame_pixel(frame, *x as u32, *y as u32) != background)
            .map(|(x, _)| x)
            .collect();

        let rightmost = number_ink.iter().copied().max().expect("a number's ink");
        text_column - rightmost - 1
    };

    let mut gaps = Vec::new();
    for screen_height in [1_080u32, 1_620, 2_160] {
        let frame = render_scrolled(&source, 0, 400, 300, screen_height, options, None, None)
            .expect("a page");
        let text_column = frame
            .lines
            .first()
            .and_then(|line| line.runs.first().map(|run| run.x))
            .expect("a painted line of text");

        // Caret before (0, 0) sits at the first run's x (the glyph column past the gutter), not 0.
        let caret = caret_rect(&frame.lines, (0, 0)).expect("a caret in the page");
        assert_eq!(
            caret.left, text_column,
            "at {screen_height} height the caret is where the text begins rather than where the numbers do"
        );

        gaps.push(room_between_the_numbers_and_the_text(&frame));
    }

    assert!(
        gaps[0] > 0 && gaps[1] > gaps[0] && gaps[2] > gaps[1],
        "the room between the numbers and the text is the display's own gap: {gaps:?}"
    );
}

/// Empty document lines paint with `runs.is_empty()` and still occupy a row; `caret_rect` at
/// `(line, 0)` returns `left == text_column` (`frame.lines[0].runs[0].x`) and sits right of all
/// gutter number ink, at screen heights 1080 and 1620.
/// WHY: `caret_rect` matches the empty row through its end-of-line branch
/// (`start + painted_text_characters == character`), and `x_within_line` falls back to
/// `(line.left, 1)`; `line.left` is the text column, not the frame edge (which is inside the gutter).
/// XREF: `src/text/text_preview/frame.rs::caret_rect`, `x_within_line`, `FrameLine::left`.
#[test]
fn a_caret_on_an_empty_line_stands_at_the_text_column_and_never_on_the_numbers() {
    let dir = scratch("gutter-empty-line");
    let source = dir.join("empty-lines.txt");
    fs::write(&source, "21 the line above\n\n\n22 the line below\n").expect("a page to draw");

    let options = TextPreviewOptions {
        full_mode: true,
        ..options()
    };

    for screen_height in [1_080u32, 1_620] {
        let frame = render_scrolled(&source, 0, 400, 300, screen_height, options, None, None)
            .expect("a page");
        let background = frame_pixel(&frame, frame.width - 1, frame.height - 1);

        // Text column, read off the non-empty first line's first run x.
        let text_column = frame.lines[0].runs[0].x;
        assert!(
            text_column > 0,
            "the page keeps a column for its numbers before the text begins"
        );

        // File lines 1 and 2 are blank: each still gets a painted row (`source.0` = 1 or 2) with
        // no runs.
        let empty: Vec<&FrameLine> = frame
            .lines
            .iter()
            .filter(|line| line.source.0 == 1 || line.source.0 == 2)
            .collect();
        assert_eq!(
            empty.len(),
            2,
            "an empty line still takes a line of the page"
        );

        for line in empty {
            assert!(
                line.runs.is_empty(),
                "an empty line has nothing on it to measure a place against"
            );

            let caret = caret_rect(&frame.lines, (line.source.0, 0)).expect("a caret on the line");
            assert_eq!(
                caret.left, text_column,
                "at {screen_height} height a caret on an empty line stands where the line's text would begin"
            );

            // Gutter number ink is present left of `text_column`, and `caret.left` is right of all
            // of it.
            let number_ink_right = (line.top..line.top + line.height)
                .flat_map(|y| (0..text_column).map(move |x| (x, y)))
                .filter(|(x, y)| frame_pixel(&frame, *x as u32, *y as u32) != background)
                .map(|(x, _)| x)
                .max();
            assert!(
                number_ink_right.is_some_and(|number| caret.left > number),
                "at {screen_height} height the caret stands clear of the number drawn beside it"
            );
        }
    }
}

/// `text_of` over the whole pinned page returns the document's drawn lines (`drawn_lines_held`),
/// never the gutter numbers: the full-mode row starts right of the hover row
/// (`frame.lines[0].runs[0].x > hovered.lines[0].runs[0].x`), yet copied lines equal the source
/// `text.lines()`.
/// XREF: `src/text/text_preview/document.rs::text_of`, `drawn_lines_held`; numbers are painted only
/// in `src/text/text_preview/layout.rs::paint`.
#[test]
fn a_copy_of_a_pinned_page_is_the_text_and_never_its_numbers() {
    let dir = scratch("gutter-copy");
    let source = dir.join("copied.txt");
    let text: String = (0..12)
        .map(|line| format!("line {line} of a page with numbers\n"))
        .collect();
    fs::write(&source, &text).expect("a page to copy");

    let options = TextPreviewOptions {
        full_mode: true,
        ..options()
    };
    let frame =
        render_scrolled(&source, 0, 400, 300, SCREEN_HEIGHT, options, None, None).expect("a page");
    let hovered = render_scrolled(
        &source,
        0,
        400,
        300,
        SCREEN_HEIGHT,
        TextPreviewOptions {
            full_mode: false,
            ..options
        },
        None,
        None,
    )
    .expect("the same page hovered");
    assert!(
        frame.lines[0].runs[0].x > hovered.lines[0].runs[0].x,
        "the page keeps a column for its numbers, which is what makes the copy worth asking about"
    );

    let whole = Selection {
        anchor: (0, 0),
        caret: (usize::MAX, usize::MAX),
    };
    let copied = text_of(&source, options, whole).expect("the page's text");

    // `text_of_lines` joins with `"\r\n"`; compare `.lines()` so only line content matters.
    assert_eq!(
        copied.lines().collect::<Vec<&str>>(),
        text.lines().collect::<Vec<&str>>(),
        "a copy is the file as it was read, not the page as it was drawn: no number is in it"
    );
}

/// Find highlight pixels only touch `x >= found.lines[1].runs[0].x` (the text column): searching
/// `"needle"` on line 1 changes > 0 pixels over the text and 0 pixels in the gutter (`x < column`).
#[test]
fn a_find_is_drawn_over_the_text_and_never_over_the_numbers() {
    let dir = scratch("gutter-find");
    let source = dir.join("searched.txt");
    fs::write(&source, "a first line\nneedle on this line\na third line\n")
        .expect("a page to search");

    let options = TextPreviewOptions {
        full_mode: true,
        ..options()
    };
    let plain =
        render_scrolled(&source, 0, 400, 300, SCREEN_HEIGHT, options, None, None).expect("a page");
    let found = render_scrolled(
        &source,
        0,
        400,
        300,
        SCREEN_HEIGHT,
        options,
        None,
        Some(FindHighlights {
            matches: vec![Selection {
                anchor: (1, 0),
                caret: (1, 6),
            }],
            current: Some(0),
        }),
    )
    .expect("a page with its find on it");

    let column = found.lines[1]
        .runs
        .first()
        .map(|run| run.x)
        .expect("the line's text");
    assert!(
        column > 0,
        "the page keeps a column for its numbers before the text begins"
    );

    let mut marks_over_the_numbers = 0;
    let mut marks_over_the_text = 0;
    for y in found.lines[1].top..found.lines[1].top + found.lines[1].height {
        for x in 0..found.width {
            if frame_pixel(&plain, x, y as u32) == frame_pixel(&found, x, y as u32) {
                continue;
            }

            if (x as i32) < column {
                marks_over_the_numbers += 1;
            } else {
                marks_over_the_text += 1;
            }
        }
    }

    assert!(
        marks_over_the_text > 0,
        "the place the query was found is painted on the page"
    );
    assert_eq!(
        marks_over_the_numbers, 0,
        "and nothing of the mark reaches the numbers standing beside the text"
    );
}

/// `character_advances` measures every non-ASCII run: Consolas has no CJK glyphs, GDI draws them
/// from a linked fallback at its own widths, and a page laid out at `chars * advance` puts later
/// runs inside earlier ink and clips wrapped tails. Asserts for `漢字Kanji` and mixed lines: runs do
/// not overlap, the last run ends inside the frame, the measured run's `advances.len()` == char
/// count and `sum(advances) == width`, CJK advance != Latin advance, and an ASCII-only run has
/// `advances: None`.
/// XREF: `src/text/text_paint.rs::character_advances`, `src/text/text_preview/layout.rs::wrap_line`.
#[test]
fn a_line_of_chinese_and_latin_is_laid_out_as_wide_as_it_is_drawn() {
    let dir = scratch("mixed-script");
    let source = dir.join("mixed.txt");
    fs::write(&source, "漢字Kanji\n漢字資料Sample file\n漢字Sample name\n")
        .expect("a written page");

    let page = render_scrolled(&source, 0, 600, 200, SCREEN_HEIGHT, options(), None, None)
        .expect("a page");

    for line in &page.lines {
        for pair in line.runs.windows(2) {
            assert!(
                pair[1].x >= pair[0].x + pair[0].width,
                "{:?} is placed inside the run before it: {} < {}",
                pair[1].text,
                pair[1].x,
                pair[0].x + pair[0].width
            );
        }

        // The last run of every line ends inside the frame: the tail a box counted too narrow lost.
        let last = line.runs.last().expect("a run of text");
        assert!(
            last.x + last.width <= page.width as i32,
            "{:?} runs past the page: {} > {}",
            last.text,
            last.x + last.width,
            page.width
        );
    }

    // A non-ASCII run carries per-char measured widths (`character_advances` fast-paths only ASCII
    // to `None`), because one advance per char does not say what GDI drew.
    let first = page.lines[0].runs.first().expect("the line's first run");
    assert_eq!(first.text, "漢字Kanji");
    let advances = first
        .advances
        .as_deref()
        .expect("a run of characters the face has no glyph for is measured");
    assert_eq!(
        advances.len(),
        first.text.chars().count(),
        "one width per character of the run"
    );
    assert_eq!(
        advances.iter().sum::<i32>(),
        first.width,
        "and the run is as wide as its characters say it is"
    );
    assert!(
        advances[0] != advances[2],
        "a Chinese glyph is not drawn at the advance of a Latin one, which is what the count did not know"
    );

    // A line whose word begins with Chinese is placed at the preceding word's measured width, not a
    // counted one: a count would place every later run too far left, which was the overlap.
    let mixed = page.lines[1]
        .runs
        .iter()
        .find(|run| run.text == "漢字資料Sample")
        .expect("the second line's Chinese word");
    let measured = mixed.advances.as_deref().expect("a measured run");
    assert_eq!(
        mixed.width,
        measured.iter().sum::<i32>(),
        "the run is as wide as the characters it is drawn from"
    );
    assert!(
        mixed.width
            > mixed.text.chars().count() as i32 * first.width / first.text.chars().count() as i32,
        "and wider than the same count of Latin characters"
    );

    // An ASCII-only run is one cell per char and carries no advances.
    assert!(
        page.lines[1]
            .runs
            .iter()
            .find(|run| run.text == "file")
            .expect("the Latin word")
            .advances
            .is_none(),
        "Latin is one cell a character and is not measured"
    );
}

/// `position_in`/`caret_rect` use a measured run's own cell edges, not an even split of `run.width`:
/// a point at `advances[..2].sum + advances[2] / 4` in `漢字Kanji` lands at place `(0, 2)` (before
/// the third char, `K`), and `caret_rect` at `(0, 2)` spans `K`'s cell.
/// XREF: `src/text/text_preview/frame.rs::position_in`, `caret_rect`, `cell_in_run`.
#[test]
fn a_press_on_a_run_of_two_scripts_lands_on_the_character_it_is_over() {
    let dir = scratch("mixed-press");
    let source = dir.join("mixed-press.txt");
    fs::write(&source, "漢字Kanji\n").expect("a written page");

    let page = render_scrolled(&source, 0, 600, 120, SCREEN_HEIGHT, options(), None, None)
        .expect("a page");
    let line = page.lines.first().expect("a painted line");
    let run = line.runs.first().expect("a run of text");
    let advances = run
        .advances
        .as_deref()
        .expect("the run is measured, since two of its characters are not the face's own");

    // A point a quarter into `K`'s cell (char index 2): `cell_in_run` picks the nearest boundary, and
    // `x - left < right - x` picks the near edge (2); at or past a cell's middle it picks cell + 1.
    let at = run.x + advances[..2].iter().sum::<i32>() + advances[2] / 4;
    let middle = line.top + line.height / 2;

    assert_eq!(
        position_in(&page.lines, at, middle),
        (0, 2),
        "a press on the `N` is a press on the third character of the line"
    );

    // `caret_rect` at (0, 2) spans `K`'s own cell: left = `run.x + advances[0] + advances[1]`,
    // width = `advances[2]`.
    let caret = caret_rect(&page.lines, (0, 2)).expect("a caret on the page");
    assert_eq!(caret.left, run.x + advances[0] + advances[1]);
    assert_eq!(caret.right - caret.left, advances[2]);
}

/// A too-wide all-Chinese line wraps at measured character widths: rows of `source.0 = 0` have
/// `source.1` equal to the running sum of prior rows' run chars, each row's last run ends inside the
/// frame, that running sum equals the line's char count, and every measured run has
/// `sum(advances) == width`.
/// XREF: `src/text/text_preview/layout.rs::wrap_line`, `src/text/text_paint.rs::character_advances`.
#[test]
fn a_line_of_chinese_is_wrapped_at_the_character_the_box_runs_out_on() {
    let dir = scratch("mixed-wrap");
    let source = dir.join("wrap.txt");
    fs::write(
        &source,
        "这是一段用来测试换行与字形测量的中文文本内容需要足够长以便在窄框中换行显示\n",
    )
    .expect("a written page");

    let options = options();
    let (_, height) = measure(&source, 320, 400, SCREEN_HEIGHT, options).expect("a measured page");
    let page = render_scrolled(&source, 0, 320, height, SCREEN_HEIGHT, options, None, None)
        .expect("a page");

    let rows: Vec<&FrameLine> = page
        .lines
        .iter()
        .filter(|line| line.source.0 == 0)
        .collect();
    assert!(
        rows.len() > 1,
        "the line is wider than the box and is drawn as more than one row"
    );

    // Rows split the document line on char boundaries: each row.source.1 equals the prior rows' char
    // sum, every row's last run ends inside the frame, and the total equals the line's char count.
    let mut next = 0usize;
    for row in &rows {
        assert_eq!(
            row.source.1, next,
            "each row starts where the one before it stopped"
        );
        let last = row.runs.last().expect("a run of text");
        assert!(
            last.x + last.width <= page.width as i32,
            "a row runs past the frame: {} > {}",
            last.x + last.width,
            page.width
        );
        next = row.source.1
            + row
                .runs
                .iter()
                .map(|run| run.text.chars().count())
                .sum::<usize>();
    }
    assert_eq!(
        next,
        "这是一段用来测试换行与字形测量的中文文本内容需要足够长以便在窄框中换行显示"
            .chars()
            .count(),
        "every character of the line is on one of its rows"
    );

    // Every measured run (`advances` Some) has `sum(advances) == run.width`.
    for row in &rows {
        for run in &row.runs {
            if let Some(advances) = run.advances.as_deref() {
                assert_eq!(
                    advances.iter().sum::<i32>(),
                    run.width,
                    "{:?} is as wide as its characters",
                    run.text
                );
            }
        }
    }
}

/// Selection wash over a measured run is cut at `run.edge(...)` character columns, and each piece
/// is drawn with `advances[start..end]` as `lpDx` (GDI lays a piece out from its own first char, so
/// without `lpDx` later pieces shift a glyph short). With selection `(0, 2)..(0, 6)` over
/// `漢字Kanji`, the first changed pixel column equals `run.x + advances[0] + advances[1]` (`K`'s
/// edge) and is strictly > `run.x + 2 * run.width / 7` (the even split).
/// XREF: `src/text/text_preview/layout.rs::paint`, `src/text/text_paint.rs::paint_run`.
#[test]
fn a_wash_over_latin_after_chinese_begins_at_the_latin() {
    let dir = scratch("mixed-wash");
    let source = dir.join("wash.txt");
    fs::write(&source, "漢字Kanji\n").expect("a written page");

    let options = options();
    let plain =
        render_scrolled(&source, 0, 320, 120, SCREEN_HEIGHT, options, None, None).expect("a page");
    let selected = render_scrolled(
        &source,
        0,
        320,
        120,
        SCREEN_HEIGHT,
        options,
        Some(Selection {
            anchor: (0, 2),
            caret: (0, 6),
        }),
        None,
    )
    .expect("a page with its selection on it");

    let run = plain.lines[0].runs.first().expect("a run of text");
    let advances = run.advances.as_deref().expect("the run is measured");
    let latin_begins = run.x + advances[0] + advances[1];

    let changed: Vec<i32> = (0..plain.width as i32)
        .filter(|x| {
            (plain.lines[0].top..plain.lines[0].top + plain.lines[0].height).any(|y| {
                frame_pixel(&plain, *x as u32, y as u32)
                    != frame_pixel(&selected, *x as u32, y as u32)
            })
        })
        .collect();

    let first = changed.first().copied().expect("the selection is painted");
    assert_eq!(
        first, latin_begins,
        "the wash begins where the two Chinese characters end, not on the split of the run's width"
    );
    // Even split of `run.width` over all 7 chars puts char 2 at `2 * run.width / 7` (inside the
    // second Chinese glyph); measured advances put it at `advances[0] + advances[1]`.
    let even_split = run.x + 2 * run.width / run.text.chars().count() as i32;
    assert!(
        first > even_split,
        "the character begins at {first}, further along than the even split's {even_split}"
    );
}

/// Per-script layout audit over fixtures for ASCII, Latin-1, Greek, Cyrillic, Armenian, Georgian,
/// Ethiopic, Hebrew, Arabic, Thai, Devanagari, Japanese, Korean, Chinese simplified/traditional,
/// kana, fullwidth, emoji, math, box-drawing and mixed text: for every row, runs do not overlap
/// (`pair[1].x >= pair[0].x + pair[0].width`), the last run ends inside the frame, every run with
/// `advances` sums to `run.width`, and drawn char count (run texts with `\n` stripped) equals
/// source char count (`\n` stripped).
/// WHY: every non-ASCII run is measured through GDI (`character_advances`), so linked-face glyph
/// widths are not approximated as `count * advance`.
/// XREF: `src/text/text_preview/layout.rs::wrap_line`, `src/text/text_paint.rs::character_advances`.
#[test]
fn a_page_of_any_script_is_laid_out_as_wide_as_it_is_drawn() {
    let dir = scratch("scripts");

    let pages: &[(&str, &str)] = &[
        ("ascii", "Difference Button Quantity and Notes\n"),
        ("latin-1", "Café naïve größe Ångström\n"),
        ("greek", "Ελληνικά γράμματα\n"),
        ("cyrillic", "Кириллица тест\n"),
        ("armenian", "Հայերեն տեքստ\n"),
        ("georgian", "ქართული ტექსტი\n"),
        ("ethiopic", "አማርኛ ጽሑፍ\n"),
        ("hebrew", "עברית שלום עולם\n"),
        ("arabic", "العربية مرحبا بالعالم\n"),
        ("thai", "ภาษาไทย สวัสดี\n"),
        ("devanagari", "हिन्दी नमस्ते\n"),
        ("japanese", "日本語のテキストです\n"),
        ("korean", "한국어 텍스트입니다\n"),
        ("chinese-simplified", "简体中文测试文本\n"),
        ("chinese-traditional", "繁體中文測試文本\n"),
        ("kana", "ひらがなカタカナ\n"),
        ("fullwidth", "ＡＢＣＤ１２３\n"),
        ("emoji", "emoji 😀 😁 🎉 test\n"),
        ("math", "∑ ∫ √ ≠ ≤ ≥ ∞\n"),
        ("box-drawing", "┌────┬────┐\n│ a  │ b  │\n└────┴────┘\n"),
        ("mixed", "漢字Kanji 漢字Sample file 漢字Sample ( , )\n"),
    ];

    for (label, text) in pages {
        let source = dir.join(format!("{label}.txt"));
        fs::write(&source, text).expect("a written page");

        let (width, height) =
            measure(&source, 1_000, 1_200, SCREEN_HEIGHT, options()).expect("a measured page");
        let page = render_scrolled(
            &source,
            0,
            width,
            height,
            SCREEN_HEIGHT,
            options(),
            None,
            None,
        )
        .expect("a page");

        for line in &page.lines {
            for pair in line.runs.windows(2) {
                assert!(
                    pair[1].x >= pair[0].x + pair[0].width,
                    "{label}: {:?} is placed inside {:?} — {} < {}",
                    pair[1].text,
                    pair[0].text,
                    pair[1].x,
                    pair[0].x + pair[0].width
                );
            }

            if let Some(last) = line.runs.last() {
                assert!(
                    last.x + last.width <= page.width as i32,
                    "{label}: {:?} runs past the frame — {} > {}",
                    last.text,
                    last.x + last.width,
                    page.width
                );
            }

            for run in &line.runs {
                if let Some(advances) = run.advances.as_deref() {
                    assert_eq!(
                        advances.iter().sum::<i32>(),
                        run.width,
                        "{label}: {:?} is not as wide as its own characters",
                        run.text
                    );
                }
            }
        }

        // Character-count check only (not order): concatenated run texts vs source text, each with
        // `\n` stripped.
        let drawn: String = page
            .lines
            .iter()
            .flat_map(|line| line.runs.iter())
            .map(|run| run.text.clone())
            .collect();
        let wanted: String = text
            .chars()
            .filter(|character| *character != '\n')
            .collect();
        let drawn: String = drawn
            .chars()
            .filter(|character| *character != '\n')
            .collect();
        assert_eq!(
            drawn.chars().count(),
            wanted.chars().count(),
            "{label}: the page draws {} characters of {} — it drew {:?}",
            drawn.chars().count(),
            wanted.chars().count(),
            drawn.chars().take(60).collect::<String>()
        );
    }
}

/// Decoding is invisible to layout: the same text as UTF-8, UTF-8+BOM, UTF-16 LE+BOM, UTF-16 BE+BOM
/// and (for Latin text) Windows-1252 yields identical `(run.text, run.x, run.width)` rows. Chinese
/// is compared over UTF-8, UTF-8+BOM, UTF-16 LE+BOM and UTF-16 BE+BOM (cp1252 cannot carry it).
/// XREF: `src/text/text_preview/source.rs::decode_text`, `legacy_encoding`.
#[test]
fn the_same_text_is_the_same_page_whatever_encoding_it_arrived_in() {
    let dir = scratch("encodings");

    let page_of = |name: &str, bytes: &[u8]| -> Vec<(String, i32, i32)> {
        let source = dir.join(name);
        fs::write(&source, bytes).expect("a written page");
        let (width, height) =
            measure(&source, 900, 400, SCREEN_HEIGHT, options()).expect("a measured page");
        let page = render_scrolled(
            &source,
            0,
            width,
            height,
            SCREEN_HEIGHT,
            options(),
            None,
            None,
        )
        .expect("a page");
        page.lines
            .iter()
            .flat_map(|line| {
                line.runs
                    .iter()
                    .map(|run| (run.text.clone(), run.x, run.width))
            })
            .collect()
    };

    // Latin: every encoding here can carry it (cp1252 legacy fallback for `.txt`).
    let latin = "Café naïve größe\n";
    let utf16: Vec<u8> = latin
        .encode_utf16()
        .flat_map(|unit| unit.to_le_bytes())
        .collect();
    let mut utf16_be = Vec::new();
    for unit in latin.encode_utf16() {
        utf16_be.extend(unit.to_be_bytes());
    }
    let mut with_bom8 = vec![0xEF, 0xBB, 0xBF];
    with_bom8.extend(latin.as_bytes());
    let mut with_bom16 = vec![0xFF, 0xFE];
    with_bom16.extend(&utf16);
    let mut with_bom16_be = vec![0xFE, 0xFF];
    with_bom16_be.extend(&utf16_be);

    let expected = page_of("latin-utf8.txt", latin.as_bytes());
    for (name, bytes) in [
        ("latin-bom8.txt", with_bom8.as_slice()),
        ("latin-le16.txt", with_bom16.as_slice()),
        ("latin-be16.txt", with_bom16_be.as_slice()),
        (
            "latin-cp1252.txt",
            b"Caf\xe9 na\xefve gr\xf6\xdfe\n".as_slice(),
        ),
    ] {
        assert_eq!(
            page_of(name, bytes),
            expected,
            "{name} is the same text and must be the same page"
        );
    }

    // Chinese: only Unicode encodings carry it; UTF-16 LE/BE differ only by the BOM byte order.
    let chinese = "漢字Kanji 漢字Sample\n";
    let utf16: Vec<u8> = chinese
        .encode_utf16()
        .flat_map(|unit| unit.to_le_bytes())
        .collect();
    let mut utf16_be = Vec::new();
    for unit in chinese.encode_utf16() {
        utf16_be.extend(unit.to_be_bytes());
    }
    let mut with_bom16 = vec![0xFF, 0xFE];
    with_bom16.extend(&utf16);
    let mut with_bom16_be = vec![0xFE, 0xFF];
    with_bom16_be.extend(&utf16_be);
    let mut with_bom8 = vec![0xEF, 0xBB, 0xBF];
    with_bom8.extend(chinese.as_bytes());

    let expected = page_of("chinese-utf8.txt", chinese.as_bytes());
    for (name, bytes) in [
        ("chinese-bom8.txt", with_bom8.as_slice()),
        ("chinese-le16.txt", with_bom16.as_slice()),
        ("chinese-be16.txt", with_bom16_be.as_slice()),
    ] {
        assert_eq!(
            page_of(name, bytes),
            expected,
            "{name} is the same text and must be the same page"
        );
    }
}

/// BOM-less UTF-16 with no ASCII has no NUL byte: raw UTF-16 LE fixtures of Chinese, Japanese,
/// Korean, bopomofo and fullwidth forms decode back to their exact text via `measure`.
/// WHY: the NUL probe (`decode_text`) only recognizes UTF-16 containing ASCII; these UTF-16 LE
/// bytes have no NUL, and any UTF-8 misread is refused as mostly control, so they reach the
/// non-Cp437 `decode_utf16_without_mark` retry, whose no-NUL branch assumes LE and requires
/// `reads_as_east_asian`. Without it the bytes fell to cp1252.
/// XREF: `src/text/text_preview/source.rs::decode_text`, `decode_utf16_without_mark`,
/// `reads_as_east_asian`.
#[test]
fn a_unicode_page_with_no_ascii_in_it_is_read_as_unicode() {
    let dir = scratch("no-mark");

    let page = |name: &str, bytes: &[u8]| -> Option<Vec<String>> {
        let source = dir.join(name);
        fs::write(&source, bytes).expect("a written page");
        let (width, height) = measure(&source, 900, 400, SCREEN_HEIGHT, options())?;
        let page = render_scrolled(
            &source,
            0,
            width,
            height,
            SCREEN_HEIGHT,
            options(),
            None,
            None,
        )
        .expect("a page");
        Some(
            page.lines
                .iter()
                .flat_map(|line| line.runs.iter())
                .map(|run| run.text.clone())
                .collect(),
        )
    };

    // Each fixture is entirely non-ASCII -> no NUL byte -> exercises the no-NUL UTF-16 retry.
    let pages: &[(&str, &str)] = &[
        ("chinese", "中文测试文本内容全文都是中文"),
        ("japanese", "日本語のテキストです"),
        ("korean", "한국어텍스트입니다이것은테스트입니다"),
        ("bopomofo", "ㄅㄆㄇㄈㄉㄊㄋㄌㄍㄎㄏ"),
        ("fullwidth", "ＡＢＣＤ１２３４"),
    ];
    for (name, text) in pages {
        let utf16: Vec<u8> = text
            .encode_utf16()
            .flat_map(|unit| unit.to_le_bytes())
            .collect();
        let drawn = page(&format!("{name}.txt"), &utf16)
            .unwrap_or_else(|| panic!("{name}: the page was refused"));
        assert_eq!(
            drawn.concat(),
            *text,
            "{name}: a UTF-16 page with no mark read as something other than itself"
        );
    }

    // UTF-16 LE with ASCII ("中文测试 abc"): high zero bytes -> NUL probe path.
    let mixed: Vec<u8> = "中文测试 abc"
        .encode_utf16()
        .flat_map(|unit| unit.to_le_bytes())
        .collect();
    assert_eq!(
        page("mixed.txt", &mixed).expect("a page").concat(),
        "中文测试 abc"
    );

    // Non-Unicode cp1252 bytes stay cp1252 Latin (`Café naïve größe`), never re-read as Chinese.
    let accented = page("accented.txt", b"Caf\xe9 na\xefve gr\xf6\xdfe").expect("a page");
    assert_eq!(accented.concat(), "Café naïve größe");
}

/// Legacy code-page bytes are not taken by the no-NUL UTF-16 path: GBK and Big5 fixtures on `.txt`
/// fall through to `decode_legacy` (Windows-1252), and the rendered text contains neither `中`
/// nor `文`.
/// WHY: as UTF-16 LE the bytes yield Hangul syllables, private-use code points and CJK
/// compatibility/Yi points; the private-use point fails `reads_as_east_asian`, so
/// `decode_utf16_without_mark` returns `None` (this app has no GBK/Big5 decoder).
/// XREF: `src/text/text_preview/source.rs::decode_text`, `decode_utf16_without_mark`,
/// `reads_as_east_asian`, `decode_legacy`.
#[test]
fn a_code_page_page_is_not_read_as_unicode() {
    let dir = scratch("code-pages");

    let shown = |name: &str, bytes: &[u8]| -> Vec<String> {
        let source = dir.join(name);
        fs::write(&source, bytes).expect("a written page");
        let (width, height) =
            measure(&source, 900, 400, SCREEN_HEIGHT, options()).expect("a measured page");
        let page = render_scrolled(
            &source,
            0,
            width,
            height,
            SCREEN_HEIGHT,
            options(),
            None,
            None,
        )
        .expect("a page");
        page.lines
            .iter()
            .flat_map(|line| line.runs.iter())
            .map(|run| run.text.clone())
            .collect()
    };

    // Fixture bytes written out literally (not encoded here): the test must not share an encoder
    // with the decoder under test. Asserts only that the UTF-16-misread `中`/`文` are absent.
    for (name, bytes) in [
        (
            "gbk.txt",
            &[0xD6u8, 0xD0, 0xCE, 0xC4, 0xB2, 0xE2, 0xCA, 0xD4][..],
        ),
        (
            "big5.txt",
            &[0xA4u8, 0xA4, 0xA4, 0xE5, 0xB4, 0xFA, 0xB8, 0xD5][..],
        ),
    ] {
        let drawn = shown(name, bytes).concat();
        assert!(
            !drawn.contains('中') && !drawn.contains('文'),
            "{name} was read as Unicode rather than as its own code page: {drawn:?}"
        );
    }
}

/// `register_listing_text(path, text)` registers the listing as the document at `path`'s stat:
/// `document` checks `listing_text_for` before reading bytes, so `drawn_lines_held`,
/// `text_of` (copy) and `find_all` (search) all see the listing lines rather than the archive
/// container bytes (`"PK\x03\x04 ..."`).
/// XREF: `src/text/text_preview/document.rs::register_listing_text`, `document`, `listing_text_for`.
#[test]
fn a_registered_listing_is_the_document_of_its_path() {
    let dir = scratch("listing-document");
    let path = dir.join("sample.zip");
    fs::write(&path, b"PK\x03\x04 not text at all").expect("an archive to post as a document");

    register_listing_text(&path, "\u{E8B7}  listed one\nlisted two\n".to_string());

    let lines = drawn_lines_held(&path, options());
    assert_eq!(
        lines.as_slice(),
        ["\u{E8B7}  listed one", "listed two"],
        "the document at the archive's path is its listing, not its bytes"
    );

    let copied = text_of(
        &path,
        options(),
        Selection {
            anchor: (0, 0),
            caret: (1, usize::MAX),
        },
    )
    .expect("a copy out of the listing");
    assert_eq!(
        copied, "\u{E8B7}  listed one\r\nlisted two",
        "copied whole, glyph and all"
    );

    let found = find_all(&path, options(), "two", false, false);
    assert_eq!(found.len(), 1, "and searched as a document is");

    // Guarded by `icon_face()` Some: `window_listing`/`listing_spans` put a leading private-use
    // glyph char (U+E000..=U+F8FF, after spaces) in the icon face and the rest in base style
    // (`text_style` of scope `source`, face `FONT_FACE`); a line with no glyph stays one base span.
    if let Some(face) = crate::text::archive_preview::icon_face() {
        let document = super::document::document(&path, options()).expect("the listing document");
        let theme = crate::text::text_theme::loaded(options().theme).expect("the theme");
        let window = super::document::styled_window(&document.key, &document, theme, 0, 2)
            .expect("a styled window");

        let first = window.line(0).expect("the listing's first row");
        assert_eq!(
            first.spans[0].text, "\u{E8B7}",
            "its glyph stands on its own"
        );
        assert_eq!(
            first.spans[0].style.face, face,
            "in the icon face, as the hover draws it"
        );
        assert_eq!(
            first.spans[1].style.face,
            crate::text::text_paint::FONT_FACE,
            "and the words after it in the text face"
        );

        let second = window.line(1).expect("a row with no glyph");
        assert_eq!(
            second.spans.len(),
            1,
            "a line with no glyph is one span, as plain text styles it"
        );
    }
}
