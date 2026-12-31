//! INVARIANT: nothing a clone receives names a profile directory — the directory the OS names
//! after the account that owns it. A leaked path is permanent in every clone, fork, and cached
//! diff of every commit that carried it.
//!
//! `no_file_names_an_account_directory` scans the files a clone receives (`published_files`:
//! tracked plus untracked non-ignored, with the no-git `walk` fallback).
//! `no_commit_message_names_an_account_directory` scans `git log HEAD` messages and author/
//! committer names and emails.
//! A bare drive letter or invented fixture path is not a leak; only a profile root followed by a
//! child name (`shapes` + `is_a_leak`) is.

use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

/// UNIT: bytes; 2 MiB. `check` skips files larger than this as build products or assets, not
/// hand-written source.
const WORTH_READING: u64 = 2 << 20;

fn is_skipped(name: &str) -> bool {
    // Directory names pruned by the no-git `walk` fallback at any depth. `.git`, `target`,
    // `.scratch`, `.tmp` are repository/build/scratch state. `.codegraph` is a code-graph tool's
    // local state (database, pid, sockets, daemon log); its log records this checkout's absolute
    // path on every daemon run. The tracked `.codegraph/.gitignore` (`*` + `!.gitignore`) keeps
    // those files out of the git-published scan (only the clean `.gitignore` itself is listed);
    // without this skip the fallback walk would flag the log on every run.
    matches!(name, ".git" | "target" | ".scratch" | ".tmp" | ".codegraph")
}

/// Byte fragments of the four profile roots that count as leaks: a Windows users directory
/// rooted after a drive colon (backslash and forward-slash spellings), and the two POSIX home
/// roots (Linux and macOS).
/// Each is split across two byte slices so this scanned file never contains a full pattern
/// literal.
fn shapes() -> Vec<Vec<u8>> {
    vec![
        [b":\\Us".as_slice(), b"ers\\".as_slice()].concat(),
        [b":/Us".as_slice(), b"ers/".as_slice()].concat(),
        [b"/hom".as_slice(), b"e/".as_slice()].concat(),
        [b"/Us".as_slice(), b"ers/".as_slice()].concat(),
    ]
}

/// Collapses every run of consecutive backslashes to one, so a raw path and its escaped spelling
/// in source text match the same `shapes` bytes.
fn collapse(bytes: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(bytes.len());
    let mut after_backslash = false;
    for &byte in bytes {
        if byte == b'\\' && after_backslash {
            continue;
        }
        after_backslash = byte == b'\\';
        out.push(byte);
    }
    out
}

fn is_separator(byte: u8) -> bool {
    byte == b'/' || byte == b'\\'
}

fn find(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    if needle.is_empty() || haystack.len() < needle.len() {
        return None;
    }
    haystack.windows(needle.len()).position(|w| w == needle)
}

/// True when `line` (already `collapse`d bytes) contains a shape followed by at least one byte
/// that is not a path separator (`/` or `\`): a profile root with something after it. A root at
/// line end or followed by a separator is not a finding.
fn is_a_leak(line: &[u8], shapes: &[Vec<u8>]) -> bool {
    shapes.iter().any(|shape| {
        find(line, shape)
            .and_then(|at| line.get(at + shape.len()))
            .is_some_and(|next| !is_separator(*next))
    })
}

/// Scans one file, pushing `"{relative}:{line}"` (1-based line) into `hits` for each leaked line.
/// Skips files larger than `WORTH_READING` and unreadable files; decodes UTF-8 lossily; `relative`
/// is `strip_prefix(root)` (falling back to the full path) as displayed by the platform.
fn check(path: &Path, root: &Path, shapes: &[Vec<u8>], hits: &mut Vec<String>) {
    if fs::metadata(path).is_ok_and(|meta| meta.len() > WORTH_READING) {
        return;
    }
    let Ok(bytes) = fs::read(path) else { return };
    let text = String::from_utf8_lossy(&bytes);

    for (number, line) in text.lines().enumerate() {
        if is_a_leak(&collapse(line.as_bytes()), shapes) {
            let relative = path.strip_prefix(root).unwrap_or(path).display();
            hits.push(format!("{relative}:{}", number + 1));
        }
    }
}

/// The files a clone receives: `git ls-files -z --cached --others --exclude-standard` under
/// `root` — tracked files plus untracked non-ignored files, i.e. what a commit can carry without
/// asking for it by name. Returns `None` when git cannot run or exits non-zero (no checkout), so
/// `hits_in` falls back to `walk`. Git-ignored files are machine-local and excluded.
fn published_files(root: &Path) -> Option<Vec<PathBuf>> {
    let output = Command::new("git")
        .args([
            "ls-files",
            "-z",
            "--cached",
            "--others",
            "--exclude-standard",
        ])
        .current_dir(root)
        .output()
        .ok()?;
    if !output.status.success() {
        return None;
    }

    Some(
        String::from_utf8_lossy(&output.stdout)
            .split('\0')
            .filter(|name| !name.is_empty())
            .map(|name| root.join(name))
            .collect(),
    )
}

/// Recursive fallback scan for a source export with no git: checks regular files and prunes
/// directories named in `is_skipped` at any depth. `DirEntry::file_type` does not follow
/// symlinks, so symlinked files and directories are neither descended nor read; unreadable
/// directories are skipped.
fn walk(dir: &Path, root: &Path, shapes: &[Vec<u8>], hits: &mut Vec<String>) {
    let Ok(entries) = fs::read_dir(dir) else {
        return;
    };

    for entry in entries.flatten() {
        let Ok(kind) = entry.file_type() else {
            continue;
        };
        let Some(name) = entry.file_name().to_str().map(str::to_owned) else {
            continue;
        };
        let path = entry.path();

        if kind.is_dir() {
            if !is_skipped(&name) {
                walk(&path, root, shapes, hits);
            }
        } else if kind.is_file() {
            check(&path, root, shapes, hits);
        }
    }
}

/// All leak hits (`"{relative}:{line}"`) under `root`: `published_files` when git answers,
/// otherwise `walk` over everything readable (source export or tarball).
fn hits_in(root: &Path) -> Vec<String> {
    let shapes = shapes();
    let mut hits = Vec::new();

    match published_files(root) {
        Some(files) => {
            for file in &files {
                check(file, root, &shapes, &mut hits);
            }
        }
        None => walk(root, root, &shapes, &mut hits),
    }

    hits
}

/// INVARIANT: `hits_in(CARGO_MANIFEST_DIR)` is empty — no published file in this repository
/// carries a profile-rooted path. The failure message lists `relative:line` hits.
#[test]
fn no_file_names_an_account_directory() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"));
    let hits = hits_in(root);

    assert!(
        hits.is_empty(),
        "these lines name a profile directory, which is named after the account that owns \
         it:\n{}\nWrite the path with a made-up directory instead — `C:\\downloads\\`, \
         `D:/Pictures/`, `/srv/media/` — or ask for it from the environment.",
        hits.join("\n")
    );
}

/// CONTRACT: `hits_in` reads only what git publishes, never the checkout directory: an ignored
/// file carrying a leak is not a hit (the temp repo expects only `tracked.rs:1`).
/// WHY: `.githooks/post-checkout` rewrites git-ignored `.cargo/target-dir.local.toml` with the
/// machine's absolute target dir on checkout while `git config rhp.targetDir` is set (the shared
/// build-cache workflow documented in CONTRIBUTING.md). A directory walk would flag that file,
/// and `.githooks/pre-push` runs `cargo test --test no_path_leaks`, blocking every push.
#[test]
fn a_file_git_ignores_is_not_read() {
    let root = std::env::temp_dir().join(format!("no-path-leaks-{}", std::process::id()));
    let _ = fs::remove_dir_all(&root);
    fs::create_dir_all(&root).unwrap();

    let Ok(init) = Command::new("git")
        .args(["init", "-q"])
        .current_dir(&root)
        .output()
    else {
        let _ = fs::remove_dir_all(&root);
        return;
    };
    if !init.status.success() {
        let _ = fs::remove_dir_all(&root);
        return;
    }

    // Built from the fragments in `shapes()`, so this file carries no pattern literal of its
    // own for the other test to find.
    let leak = format!(
        "dir = \"C{}someone\"\n",
        String::from_utf8_lossy(&shapes()[1])
    );

    fs::write(root.join(".gitignore"), "local.toml\n").unwrap();
    fs::write(root.join("local.toml"), &leak).unwrap();
    fs::write(root.join("tracked.rs"), &leak).unwrap();

    let hits = hits_in(&root);

    let _ = fs::remove_dir_all(&root);

    assert_eq!(
        hits,
        vec!["tracked.rs:1".to_owned()],
        "only what a clone receives is read: the ignored file is this checkout's own and \
         never leaves it, and the tracked one is what a push publishes"
    );
}

/// Fields `git log --format` asks for per commit, in order: `%h`, `%B`, `%an`, `%ae`, `%cn`,
/// `%ce` (short hash, message, author name/email, committer name/email).
const COMMIT_FIELDS: usize = 6;

/// Parse `git log HEAD -z --format=%h%x00%B%x00%an%x00%ae%x00%cn%x00%ce%x00` output into one
/// `[hash, message, author name, author email, committer name, committer email]` per commit.
///
/// INVARIANT: with `-z` git terminates every record (the last one included) with a NUL after the
/// format's own trailing `%x00`, so each commit contributes `COMMIT_FIELDS` fields plus one empty
/// separator field and the text ends on the `-z` NUL (one trailing empty split item). `None`
/// when the text does not have that exact shape: a misaligned record must fail the history scan,
/// never be skipped (the old newline-terminated `chunks(7)` walk shifted one field per record and
/// dropped the final short chunk, so it under-checked every commit after the first).
fn commit_records(text: &str) -> Option<Vec<[&str; COMMIT_FIELDS]>> {
    let mut fields: Vec<&str> = text.split('\0').collect();
    if fields.last() == Some(&"") {
        fields.pop();
    }
    if fields.is_empty() {
        return Some(Vec::new());
    }
    if !fields.len().is_multiple_of(COMMIT_FIELDS + 1) {
        return None;
    }

    let mut records = Vec::new();
    for chunk in fields.chunks(COMMIT_FIELDS + 1) {
        let (record, separator) = chunk.split_at(COMMIT_FIELDS);
        if separator.len() != 1 || !separator[0].is_empty() {
            return None;
        }
        records.push(record.try_into().ok()?);
    }

    Some(records)
}

/// INVARIANT: `git log HEAD` messages (`%B`) and author/committer names and emails (`%an`, `%ae`,
/// `%cn`, `%ce`) contain no profile-rooted path; a path in a message reaches every clone like one
/// in a fixture, and a file scan cannot see it.
///
/// Only HEAD's ancestry is walked: commits on other branches or tags are not its ancestors and
/// are invisible here. Scanning every ref would be stronger but could never pass — an immutable
/// tag is not a fix that is available.
/// CONTRACT: `-z` makes every record NUL-terminated (no newline between commits); `commit_records`
/// refuses any text whose records do not split into `COMMIT_FIELDS` fields plus one empty
/// separator, so the test fails instead of silently skipping a shifted field.
#[test]
fn no_commit_message_names_an_account_directory() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR"));
    let shapes = shapes();

    let Ok(history) = Command::new("git")
        .args([
            "log",
            "HEAD",
            "-z",
            "--format=%h%x00%B%x00%an%x00%ae%x00%cn%x00%ce%x00",
        ])
        .current_dir(root)
        .output()
    else {
        // Not a checkout (source export or tarball): no history to read.
        return;
    };
    if !history.status.success() {
        // No HEAD to walk: nothing to assert about a history that is not there.
        return;
    }

    let text = String::from_utf8_lossy(&history.stdout);
    let records = commit_records(&text)
        .expect("every commit record splits into six fields plus its NUL separator");
    let mut commits = Vec::new();

    for record in &records {
        let named = record[1..]
            .iter()
            .flat_map(|field| field.lines())
            .any(|line| is_a_leak(&collapse(line.as_bytes()), &shapes));
        if named {
            commits.push(record[0]);
        }
    }

    assert!(
        commits.is_empty(),
        "these commits carry a profile directory in their message or in a name they were \
         written under, which every clone of this branch inherits:\n{}\n\
         `git log -1 <commit>` to see the line. A message is not a file, so nothing else in \
         this repository is watching it.",
        commits.join("\n")
    );
}

/// `commit_records` keeps every commit (last one included) in six fields of its own and rejects a
/// misaligned record instead of skipping a field.
#[test]
fn git_log_records_split_into_commits_with_six_fields_each() {
    // Written as `git log -z --format=%h%x00%B%x00%an%x00%ae%x00%cn%x00%ce%x00` lays it out:
    // six NUL-terminated fields per commit, then `-z`'s record NUL (the empty separator field).
    let text = concat!(
        "aaa\0first subject\0Ann\0ann@example.test\0Ann\0ann@example.test\0\0",
        "bbb\0second subject\n\nsecond body\0Bob\0bob@example.test\0Bob\0bob@example.test\0\0",
    );
    let records = commit_records(text).expect("six fields plus a NUL separator per commit");

    assert_eq!(
        records.len(),
        2,
        "every commit is read, the last one included"
    );
    assert_eq!(
        records[0],
        [
            "aaa",
            "first subject",
            "Ann",
            "ann@example.test",
            "Ann",
            "ann@example.test"
        ]
    );
    assert_eq!(
        records[1][0], "bbb",
        "the second commit's hash is its own field"
    );
    assert_eq!(
        records[1][1], "second subject\n\nsecond body",
        "a multi-line message stays in its `%B` field"
    );
    assert_eq!(
        records[1][5], "bob@example.test",
        "and the last commit is scanned whole"
    );

    assert_eq!(
        commit_records(""),
        Some(Vec::new()),
        "no commits, no records"
    );
    // One NUL short of the separator: the shape a shifted `chunks` walk cannot notice.
    assert_eq!(
        commit_records("aaa\0first subject\0Ann\0ann@example.test\0Ann\0ann@example.test\0"),
        None,
        "a record without its separator field is refused rather than skipped"
    );
}
