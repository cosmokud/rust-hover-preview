//! INVARIANT: test modules under `src/ui/preview_window` create windows hidden and show them
//! unactivated, so a `cargo test` run never steals the caret from the user's terminal and never
//! leaves a visible rectangle over the desktop.
//!
//! The guard scans the raw text of the suite's test modules (`is_a_test_module`: a file named
//! `tests.rs` or a file directly under a `tests` directory, recursively under `PREVIEW_WINDOW`)
//! and fails on:
//! - a `CREATED` call whose arguments contain `WS_VISIBLE` and not `WS_CHILD`: a visible
//!   top-level window activates at creation; `WS_CHILD` is exempt because children cannot
//!   activate.
//! - a `SHOWN` call whose arguments contain none of `SHOWS_THAT_TAKE_NOTHING`
//!   (`SW_SHOWNOACTIVATE`, `SW_HIDE`, `SW_MINIMIZE`, `SW_RESTORE`); any other show activates or
//!   is not on the allowlist (e.g. `SW_SHOW`, `SW_SHOWNORMAL`, `SW_SHOWMINNOACTIVE`).
//!
//! A window that must be on the desktop goes through `a_window_of_the_suite` in
//! `src/ui/preview_window/tests.rs`: created hidden, made layered at alpha 0 and non-activating
//! by `keep_a_window_of_the_suite_unseen`, then shown with `show_a_window_of_the_suite`
//! (`SW_SHOWNOACTIVATE`).
//!
//! GOTCHA: `calls` is a raw substring search, not a Rust parser; occurrences inside comments and
//! string literals count as calls. Never spell either call prefix (the `CREATED`/`SHOWN`
//! constants, trailing `(` included) in a scanned test module's comments.
//!
//! Not checked: whether a window that is up is actually drawn. Suite windows are layered at alpha
//! 0 (`a_window_of_the_suite`). The stand-ins in
//! `src/ui/preview_window/tests/pin_taskbar_window.rs` are real opaque windows shown unactivated
//! (no caret taken); `pin_taskbar_mirror::take_the_picture_of` reads them through
//! `pin_taskbar_mirror::capture_window_pixels` (in-memory layered surface/media pixels or
//! `surfaces::print_window_pixels`, never the desktop DC), and
//! `a_film_host_moved_from_the_bubble_into_the_taskbar_holds_the_picture_its_bubble_collapse_took`
//! reads a pixel via `what_the_desktop_shows_at` -> `surfaces::screen_pixels` (a `BitBlt` of the
//! composed desktop).
//!
//! Four tests in that file are `#[ignore]`d because pixel capture needs a real opaque on-screen
//! window (their `#[ignore]` messages say the window read must be opaque and on the screen):
//! `a_pin_put_away_holds_the_picture_taken_while_its_windows_are_up`,
//! `a_button_made_again_holds_no_picture_of_the_pin_the_button_before_belonged_to`,
//! `a_film_hosts_button_holds_a_picture_of_the_host_itself`,
//! `a_film_host_moved_from_the_bubble_into_the_taskbar_holds_the_picture_its_bubble_collapse_took`.
//! `cargo test -- --ignored` runs them.

use std::fs;
use std::path::{Path, PathBuf};

/// Repo-relative directory recursively scanned for test modules.
const PREVIEW_WINDOW: &str = "src/ui/preview_window";

/// Call prefixes searched for in scanned source; each ends with `(` because `calls` locates the
/// argument list through the byte before the name's end.
const CREATED: &str = "CreateWindowExW(";
const SHOWN: &str = "ShowWindow(";

/// Allowed `SHOWN` arguments: the non-activating show used to put a suite window up, plus hide,
/// minimize and restore (behaviors under test, not ways to show a window).
/// CONTRACT: matched as substrings of the argument text; any other show constant fails the scan.
const SHOWS_THAT_TAKE_NOTHING: [&str; 4] =
    ["SW_SHOWNOACTIVATE", "SW_HIDE", "SW_MINIMIZE", "SW_RESTORE"];

/// True for a path counted as a test module: a file named `tests.rs` anywhere under the scanned
/// tree, or a file whose immediate parent directory is named `tests`.
/// GOTCHA: only the immediate parent is checked, so a file in a subdirectory below `tests/` does
/// not match.
/// App code is out of scope: this guard only holds test modules to the window rules.
fn is_a_test_module(path: &Path) -> bool {
    let named_tests = path.file_name().is_some_and(|name| name == "tests.rs");
    let under_tests = path
        .parent()
        .and_then(Path::file_name)
        .is_some_and(|name| name == "tests");

    named_tests || under_tests
}

/// Collects every `.rs` file under `dir` recursively into `out` (unsorted;
/// `the_suites_own_modules` sorts so findings are stable across machines). Unreadable directories
/// are skipped.
fn rust_files(dir: &Path, out: &mut Vec<PathBuf>) {
    let Ok(entries) = fs::read_dir(dir) else {
        return;
    };

    for entry in entries.flatten() {
        let path = entry.path();
        if path.is_dir() {
            rust_files(&path, out);
        } else if path.extension().is_some_and(|kind| kind == "rs") {
            out.push(path);
        }
    }
}

/// Slice `text[from..=close]`: from the opening `(` at `from` through its matching `)`, stepping
/// over `"..."` literals (`\` escapes) so a bracket or word inside a string is not read as the
/// call's own. Returns `&text[from..]` when the paren is never closed.
/// GOTCHA: comments, char literals and raw strings are not parsed; a `(` or `"` there skews depth
/// or string state.
fn arguments_of(text: &str, from: usize) -> &str {
    let bytes = text.as_bytes();
    let mut depth = 0usize;
    let mut index = from;
    let mut in_string = false;

    while index < bytes.len() {
        let byte = bytes[index];
        if in_string {
            if byte == b'\\' {
                index += 1;
            } else if byte == b'"' {
                in_string = false;
            }
        } else {
            match byte {
                b'"' => in_string = true,
                b'(' => depth += 1,
                b')' => {
                    depth -= 1;
                    if depth == 0 {
                        return &text[from..=index];
                    }
                }
                _ => {}
            }
        }
        index += 1;
    }

    &text[from..]
}

/// Every occurrence of `name` in `text` (raw substring search; matches inside comments and string
/// literals count), as `(1-based line number, arguments_of slice)`.
/// CONTRACT: `name` must end with `(`, the byte `arguments_of` starts at.
/// GOTCHA: a comment in a scanned module that spells either call prefix (`CREATED`/`SHOWN`) is
/// scanned as a call whose arguments run to the next `)`.
fn calls<'a>(text: &'a str, name: &str) -> Vec<(usize, &'a str)> {
    let mut found = Vec::new();
    let mut at = 0;

    while let Some(offset) = text[at..].find(name) {
        let start = at + offset + name.len() - 1;
        let line = text[..start].lines().count() + 1;
        found.push((line, arguments_of(text, start)));
        at = start + 1;
    }

    found
}

/// Every `.rs` test module under `root/src/ui/preview_window` (`is_a_test_module`), sorted by
/// path, as `(path, text)`; unreadable files are skipped.
fn the_suites_own_modules(root: &Path) -> Vec<(PathBuf, String)> {
    let mut files = Vec::new();
    rust_files(&root.join(PREVIEW_WINDOW), &mut files);
    files.sort();
    files.retain(|path| is_a_test_module(path));

    files
        .into_iter()
        .filter_map(|path| {
            let text = fs::read_to_string(&path).ok()?;
            Some((path, text))
        })
        .collect()
}

/// Finding label for `path`: `strip_prefix(root)` so paths are checkout-relative, falling back to
/// the full path when `root` is not a prefix.
fn named(root: &Path, path: &Path) -> String {
    path.strip_prefix(root)
        .unwrap_or(path)
        .display()
        .to_string()
}

/// Findings (`"{path}:{line}"`) for every `CREATED` call whose arguments contain `WS_VISIBLE` and
/// not `WS_CHILD` (raw substring checks). `WS_CHILD` is exempt: a child cannot activate.
fn created_visible(modules: &[(PathBuf, String)], root: &Path) -> Vec<String> {
    let mut hits = Vec::new();

    for (path, text) in modules {
        for (line, arguments) in calls(text, CREATED) {
            // `WS_CHILD` is exempt: a child has no activation of its own to take.
            if arguments.contains("WS_VISIBLE") && !arguments.contains("WS_CHILD") {
                hits.push(format!("{}:{line}", named(root, path)));
            }
        }
    }

    hits
}

/// Findings (`"{path}:{line}"`) for every `SHOWN` call whose arguments contain none of
/// `SHOWS_THAT_TAKE_NOTHING` (raw substring checks).
fn shown_by_an_activating_call(modules: &[(PathBuf, String)], root: &Path) -> Vec<String> {
    let mut hits = Vec::new();

    for (path, text) in modules {
        for (line, arguments) in calls(text, SHOWN) {
            let takes_nothing = SHOWS_THAT_TAKE_NOTHING
                .iter()
                .any(|show| arguments.contains(show));
            if !takes_nothing {
                hits.push(format!("{}:{line}", named(root, path)));
            }
        }
    }

    hits
}

/// INVARIANT: no scanned test module passes `WS_VISIBLE` without `WS_CHILD` to `CREATED`.
/// Also fails if no `tests.rs` module was found, so a broken walk cannot pass vacuously.
#[test]
fn no_window_of_the_suite_is_created_visible() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"));
    let modules = the_suites_own_modules(root);

    assert!(
        modules
            .iter()
            .any(|(path, _)| path.file_name().is_some_and(|name| name == "tests.rs")),
        "the walk found no test module under {PREVIEW_WINDOW}, so it is guarding nothing: it reads \
         the suite as `tests.rs` beside the part it tests and every file under a directory named \
         `tests`, and neither was there"
    );

    let hits = created_visible(&modules, root);

    assert!(
        hits.is_empty(),
        "these windows are created with `WS_VISIBLE`, which activates them wherever they stand — \
         that is what takes the caret out of whatever the user is typing in while the suite runs:\n{}\n\
         Make the window hidden, make it composited-as-nothing and show it unactivated instead — \
         `a_window_of_the_suite` in `src/ui/preview_window/tests.rs` is that road, and it keeps the \
         window on the desktop for the tests that ask the desktop about it.",
        hits.join("\n")
    );
}

/// INVARIANT: every `SHOWN` call in the scanned test modules has one of `SHOWS_THAT_TAKE_NOTHING`
/// in its arguments.
#[test]
fn no_window_of_the_suite_is_shown_by_an_activating_call() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"));
    let modules = the_suites_own_modules(root);
    let hits = shown_by_an_activating_call(&modules, root);

    assert!(
        hits.is_empty(),
        "these windows are shown by a call that activates them, which takes the keyboard from the \
         user the way a create in `WS_VISIBLE` does:\n{}\n\
         Show them with `SW_SHOWNOACTIVATE` — or `show_a_window_of_the_suite` — and let the hide, \
         the minimize and the restore that are the behaviour under test be the only others.",
        hits.join("\n")
    );
}

/// Vacuity guard for the two scans above: the suite modules must contain at least one `CREATED`
/// call, and a module directly under `PREVIEW_WINDOW` (beside the part, not in `tests/`) must
/// contain `a_window_of_the_suite`, proving the walk reads the real suite tree.
#[test]
fn the_scan_reads_the_windows_the_suite_makes() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"));
    let modules = the_suites_own_modules(root);

    let made = modules
        .iter()
        .map(|(_, text)| calls(text, CREATED).len())
        .sum::<usize>();
    assert!(
        made > 0,
        "no window of the suite's own was found under {PREVIEW_WINDOW}: the modules were read \
         ({}) and none of them makes one",
        modules.len()
    );

    let beside_the_part = root.join(PREVIEW_WINDOW);
    let factory = modules
        .iter()
        .find(|(path, _)| path.parent() == Some(beside_the_part.as_path()))
        .map(|(_, text)| text.contains("a_window_of_the_suite"))
        .unwrap_or(false);
    assert!(
        factory,
        "`tests.rs` beside the part the suite tests is where the suite's windows are made and where \
         the road that makes one unseen lives, and this walk did not find it: the walk is reading \
         the wrong tree"
    );
}
