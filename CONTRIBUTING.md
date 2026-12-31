# Contributing to Rust Hover Preview

Thank you for your interest in contributing. This guide shows how to set up the project, what the checks do, and what they do not cover.

## Code of Conduct

This project follows the [Contributor Covenant Code of Conduct](CODE_OF_CONDUCT.md). By participating, you agree to follow it. Report unacceptable behavior by opening an issue at https://github.com/cosmokud/rust-hover-preview/issues.

## Ways to contribute

You do not need to write code to help. Useful contributions include:

- Reporting bugs (something does not work as expected).
- Suggesting new features or improvements.
- Improving documentation (README, comments, guides).
- Fixing bugs or implementing features.
- Translating the UI. Languages are JSON files under `lang/`; see [docs/translations.md](docs/translations.md). A partial translation is welcome.
- Testing preview builds and reporting what you find.

## Before you start

1. Check the [open issues](https://github.com/cosmokud/rust-hover-preview/issues) to see if your bug or idea is already reported. If it is, add a comment instead of opening a duplicate.
2. For a new feature or a large change, open an issue first and describe your idea. This avoids duplicate work and lets maintainers give feedback early.
3. If you want to work on an existing issue, leave a comment to say so.

## Getting set up

Requirements: Windows 11, Rust 1.98.1 (pinned by `rust-toolchain.toml`), Visual Studio Build Tools (MSVC / C++), and the Windows SDK.

```bash
git clone https://github.com/cosmokud/rust-hover-preview.git
cd rust-hover-preview
cargo build
cargo test
```

`cargo build --release` writes the release binary to `target/release/rust-hover-preview.exe`.

`cargo test` uses folders of its own, not your machine's. A test build keeps its `config.ini`, engine records, and browser profiles under `%TEMP%\rust-hover-preview-tests`, so a test run never touches the settings of an app you already have running.

### Share one build cache between checkouts

To share one build cache between checkouts and worktrees, set `git config rhp.targetDir <path>`. The repo's `post-checkout` hook writes that path into `.cargo/target-dir.local.toml` (git-ignored), which `.cargo/config.toml` includes. `git worktree add` runs the hook too, so a fresh worktree gets it with no manual step. Each checkout then builds into the same directory, so each dependency is compiled and stored once.

A shared directory cannot share this package. Cargo's artifact and fingerprint names do not include a checkout's path, and cargo ignores an artifact's own modification time. A build in one checkout can therefore look fresh against another's recorded inputs and leave that tree's binary behind. The hook touches `src/main.rs`, which marks the package dirty through `cargo:rerun-if-changed=src` in `build.rs`. A build in another checkout then relinks this package, and nothing else.

With nothing set, cargo uses the checkout's own `target/`. The hook runs only where the repo's hooks are the configured ones (`git config core.hooksPath .githooks`).

See [README.md](README.md) for app usage, [docs/tray.md](docs/tray.md) for the tray menu, [docs/configuration.md](docs/configuration.md) for every `config.ini` setting, and [ARCHITECTURE.md](ARCHITECTURE.md) for the full system overview.

## Making changes

1. Create a branch from `main` with a short, descriptive name:

   ```bash
   git checkout -b fix/short-description
   ```

2. Make your changes. Follow the existing code style and keep changes focused: one issue per branch. Do not reformat code you did not touch unless formatting is the change itself. A whole-tree formatting sweep is its own branch: one `cargo fmt --all` commit with nothing else.

3. Format, check, and test before you push:

   ```bash
   cargo fmt --all -- --check
   cargo clippy --all-targets -- -D warnings
   cargo test
   ```

   Fix any failure before opening a pull request. `rust-toolchain.toml` pins the toolchain, so cargo, rustfmt, and clippy give the same answers on every machine and in CI. No workflow runs on a push or pull request: `manual-ci.yml` runs the path gate (`cargo test --test no_path_leaks`), the formatter, the linter, and the test suite, and you start it by hand from the Actions tab. `deploy.yml` runs when a `v*.*.*` tag is pushed: it checks the tag against `Cargo.toml` and the `CHANGELOG.md` heading, runs the path gate, and builds and publishes the release. `manual-deploy.yml` builds and publishes an existing tag by hand, and `test-deploy.yml` dry-runs the deploy path.

   `pwsh -File scripts/verify.ps1` runs the checks in one command. Use `-Fast` for the compile-and-targets loop, `-Pure` for a session with no desktop, `-Filter <name>` for one test, and `-NoTest` for a change the suite has nothing to say about.

   To start a release cycle, run `pwsh -File scripts/bump-version.ps1`. It bumps the patch version in `Cargo.toml` and `Cargo.lock` and opens a `## [X.Y.Z] - Unreleased` section in `CHANGELOG.md`. Use `-Version X.Y.Z` to set another version. The deploy workflow checks the tag against the version in `Cargo.toml` and the `## [<version>]` heading in `CHANGELOG.md`; it does not read `Cargo.lock`. The script is not interactive, keeps each file's line endings, and writes nothing until all its checks pass.

   If your change adds or updates a dependency in `Cargo.lock`, run `pwsh -File generate-attribution.ps1` and commit the updated `THIRD-PARTY.md`, `LICENSES/`, and `NOTICES/` files.

4. Write a clear commit message in the present tense. For example, `Fix preview placement on second monitor`, not `Fixed...`.
5. Push your branch and open a pull request against `main`.

## Checks and what they cost

Measured warm on the pinned toolchain: a clean build takes minutes, because the 194 dependencies in the lock include native C and C++ in the image and archive crates. After that, `cargo check --all-targets` takes about 5 s, `cargo clippy --all-targets -- -D warnings` about 0.3 s, `cargo fmt --all -- --check` about 1.5 s, and `cargo test` about 12 s of test time.

## Running one test

The suite has over 1,400 tests, so filters are the way to work on one test. Cargo matches a filter against a test's path, so a module name is a filter. `--test <name>` picks one file under `tests/` instead of the whole target:

```bash
cargo test pin_zoom              # 49 tests in 0.4 s
cargo test config                # 106 tests in 0.36 s
cargo test --test no_path_leaks  # one file under tests/, 0.8 s
```

## The suite and the desktop

The default suite creates real windows, so it needs an interactive Windows session. One helper, `src/ui/preview_window/tests.rs::a_window_of_the_suite`, creates each window as a layered window at zero alpha, shown without activation, so nothing is drawn on the desktop. A headless session has nothing for those windows to answer. In that case, verify the data layers instead: `formats`, `config`, `readers`, and `text` read files, parse bytes, and return values. `preview_window` and `explorer_hook` give no signal without a desktop: their tests are written for a real window or an Explorer view, so a failure means the session answered, not that your change broke something.

## Tests that do not run by default

38 tests carry `#[ignore]`. They start a third-party program, ask the network, or use a desktop that a suite run must not take over (a window shown, a pointer driven, the composed desk). Each message names its input. `grep -rn '#[ignore' src tests` finds all of them with their reasons.

Engine tests take one variable each:

- `RHP_OFFICE_PROBE`, `RHP_LIBRE_PROBE`, `RHP_PEAZIP_PROBE`, `RHP_CALIBRE_PROBE`, `RHP_COMIC_PROBE`, `RHP_CONTENT_PROBE`, `RHP_PDF_PROBE`, `RHP_WEBVIEW_PROBE`
- `RHP_AUDIO_PROBE`, `RHP_AUDIO_FACTS_PROBE`, `RHP_VIDEO_PROBE`
- `RHP_VIDEO_PERF` for a film played at the display's own size, and `RHP_VIDEO_PERF_BOX` for its box

The rest take no variable: the network check in `app::updates`, the real mpv in `mpv_ipc`, the audio stream in `tests/audio_bands`, the pointer probes in `tests/probes`, and the four composed-desktop reads in `tests/pin_taskbar_window` (which cannot run headless). `cargo test -- --ignored` runs them.

## Hooks

Run `git config core.hooksPath .githooks` to enable the hooks:

- `prepare-commit-msg` refuses a message that names a profile directory, which can reach every clone the way a path in a fixture does. `--no-verify` does not skip it.
- `pre-push` runs `cargo test --test no_path_leaks` over the tracked tree and its commit messages, and stops the push on failure. Build on a drive, not a Windows-hosted share: a share gives cargo's session directory no file locking.
- `pre-commit` runs `cargo fmt --all -- --check`, then `cargo clippy --all-targets -- -D warnings` if the cargo target directory already holds a build. A first commit in a fresh clone skips the lint instead of paying for a 194-dependency compile. It stops the commit on failure and prints the command that fixes the problem. It runs no test, so it cannot hang. `RHP_SKIP_PRECOMMIT=1 git commit ...` skips both checks for that one commit and prints that it did. On a checkout on a Windows-hosted share, where cargo cannot build at all, the lint is skipped. Formatting is still checked there, since it writes nothing when it passes.

## Opening a pull request

- Fill in the pull request template: what you changed, why, and how you tested it.
- Link the issue it fixes, if there is one (for example, `Fixes #12`).
- Keep the pull request focused. If you notice something unrelated, open a separate issue or pull request for it.
- A maintainer will review your pull request. You may be asked to make changes; just push new commits to the same branch.

## Reporting bugs

Use the bug report issue template and include:

- What you expected to happen and what happened instead.
- Steps to reproduce the problem.
- App version, Windows version, and anything unusual about your setup.
- Screenshots, logs, or sample files if they help. Remove private data first.

## Suggesting features

Use the feature request issue template. Describe the problem your idea solves, what you would like to happen, and any alternatives you considered.

## Questions

If you are unsure about anything, ask in an issue. Beginners are welcome, and no question is too small.
