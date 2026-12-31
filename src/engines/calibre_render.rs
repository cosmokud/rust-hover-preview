//! Ebook pages produced by an installed Calibre (`ebook-convert.exe`).
//!
//! Scope: ebook formats this app has no reader for; `crate::formats::calibre_formats` is the
//! format list and the reasons each name is or is not in it. The engine is the user's own
//! installation, never bundled or linked, and is run as a user runs it: `<book>` in, one PDF out,
//! no other arguments. The PDF is cached through `document_cache::store` under `ENGINE_NAME`
//! (`"calibre"`) as `PageKind::Pdf`, keyed by book + version + engine, so every hover after the
//! first reads the kept page instead of converting again. The page is drawn at
//! `PreviewType::Calibre`'s scale, backdrop and gate, which share `PreviewType::Ebook`'s:
//! `src/ui/preview_window/preview_scale.rs`, `src/formats/routing.rs::backdrop_of`,
//! `src/config/config/setting_types.rs::PreviewType::enabled_in`.
//!
//! INVARIANT: only names `crate::formats::calibre_formats::is_engine_ebook` claims are asked
//! about (bytes outrank name); `request` rechecks it plus `available()`. A book the engine will
//! not convert leaves a refusal mark (`document_cache::refuse`), read via `refused(path)`; marks
//! expire after `document_cache::REFUSAL_TTL` (120 s), so a bad list entry costs one conversion
//! per window, not one forever.
//!
//! ORDER / THREADING: `ebook-convert` is a Python program that walks every page of the book and
//! takes seconds at least, so it never runs on the preview loop. `request` queues on the single
//! `WORKER` thread (`supervisor::Worker`: one conversion at a time, newest queued request replaces
//! the waiting one) and returns without waiting. Callers poll `rendered_page` / `refused`; a hover
//! that outlives the loop's 25 s cap (`OFFICE_RENDER_WAIT_SECS`,
//! `src/ui/preview_window/media_data.rs`) stops waiting, the conversion runs on, and the landed
//! page serves the next hover. A conversion past `engine_give_up()` (`engine_give_up_seconds` in
//! `config.ini`; UNIT: seconds, default 60, clamp 1..=3600 in
//! `src/config/config/defaults.rs::sanitize_engine_give_up_secs`) is ended and its book refused.
//!
//! GOTCHA: no TTL row in the `Engine` submenu (`docs/tray.md`): `ebook-convert` converts one book
//! and exits, so there is no process to keep warm (same shape as `imagemagick_render` /
//! `peazip_render`, unlike `office_render` / `libreoffice_render` / the WebView2 hosts). The lever
//! for repeat hovers is the page cache (`document_cache_mb`), not a TTL.

use crate::config::config::{decode_budget_bytes, engine_give_up, AppConfig};
use crate::engines::document_cache::{self, PageKind};
use crate::engines::supervisor::{self, Adapter, Worker};
use once_cell::sync::Lazy;
use std::path::{Path, PathBuf};
use std::process::Stdio;
use std::time::Duration;

/// Engine name in this engine's `document_cache` keys; distinct from the Office engine names, and
/// not one of `src/engines/document_cache.rs::is_office_engine`'s names, so its page files carry
/// the bare hash (`document_cache::key`).
pub const ENGINE_NAME: &str = "calibre";

/// Converter binary inside the Calibre installation; the one entry point for every format here.
const ENGINE_IMAGE: &str = "ebook-convert.exe";

/// Poll interval of the give-up wait (`supervisor::wait`).
const CONVERSION_POLL: Duration = Duration::from_millis(100);

/// Locate `ebook-convert.exe`, cached once per process in `FOUND`.
///
/// ORDER: (1) `C:\Program Files\Calibre2`, `C:\Program Files (x86)\Calibre2` (Windows installer
/// default folder; `Calibre2` is the install name, not a version); (2) portable
/// `calibre/ebook-convert.exe` beside `config.ini` (`AppConfig::config_path`), then beside the
/// running exe (`std::env::current_exe`).
/// GOTCHA: `PATH` is never searched; only a Calibre installation counts.
fn converter() -> Option<PathBuf> {
    static FOUND: Lazy<Option<PathBuf>> = Lazy::new(|| {
        for candidate in [
            r"C:\Program Files\Calibre2",
            r"C:\Program Files (x86)\Calibre2",
        ] {
            let path = Path::new(candidate).join(ENGINE_IMAGE);
            if path.is_file() {
                return Some(path);
            }
        }

        let mut portable: Vec<PathBuf> = Vec::new();

        if let Some(beside_config) =
            AppConfig::config_path().and_then(|path| path.parent().map(Path::to_path_buf))
        {
            portable.push(beside_config.join("calibre").join(ENGINE_IMAGE));
        }
        if let Some(beside_app) = std::env::current_exe()
            .ok()
            .and_then(|exe| exe.parent().map(Path::to_path_buf))
        {
            portable.push(beside_app.join("calibre").join(ENGINE_IMAGE));
        }

        portable.into_iter().find(|path| path.is_file())
    });

    FOUND.clone()
}

/// Whether `converter` found an installed `ebook-convert.exe`.
pub fn available() -> bool {
    converter().is_some()
}

/// Kept page for this version of `path`, if any (`document_cache::page`); the "has the engine
/// answered yet?" poll, starting and waiting on nothing.
/// CONTRACT: returns the cached path as-is with no PDF-header check (unlike
/// `cli_office_render::rendered_page`); `document_cache::page` only checks the file still exists
/// and stamps its LRU use. Callers poll this while waiting on [`request`].
pub fn rendered_page(path: &Path) -> Option<PathBuf> {
    document_cache::page(path, ENGINE_NAME).map(|page| page.path)
}

/// Whether a refusal mark exists for this version of `path` (`document_cache::refused`).
/// CONTRACT: `convert`/`run` leave the mark when no page is produced; it keeps an unreadable book
/// from being converted again and ends a waiting hover's wait rather than running out its cap.
/// Marks expire after `document_cache::REFUSAL_TTL` (120 s), so a transient failure (locked,
/// half-copied, engine still installing) is retried.
pub fn refused(path: &Path) -> bool {
    document_cache::refused(path, ENGINE_NAME)
}

/// Queue a conversion of `path` on `WORKER`; returns without waiting.
///
/// CONTRACT: no-op unless `crate::formats::calibre_formats::is_engine_ebook(path)` and
/// `available()`; also no-op when a page (`rendered_page`) or refusal (`refused`) is already
/// cached, or when `path` is already the run in flight (`supervisor::running_source`). Callers
/// watch `rendered_page` / `refused`.
pub fn request(path: &Path) {
    if !crate::formats::calibre_formats::is_engine_ebook(path) || !available() {
        return;
    }
    if rendered_page(path).is_some() || refused(path) {
        return;
    }

    // End a run past the give-up bound instead of queueing behind it: `supervisor::end_hung` ends
    // the recorded overrun child (the worker's `supervisor::wait` returns `Some(status)`), the run
    // then finds no `%PDF-` output and `convert` refuses the book, freeing the worker thread for
    // newer requests.
    supervisor::end_hung(Adapter::Calibre, engine_give_up());

    // This book is already the run in flight: the in-flight request covers it, and queueing it
    // again would convert it a second time afterwards. A request for a different book replaces
    // whatever waits in `WORKER`'s one-slot queue (newest hover wins, like the loader's slot).
    if supervisor::running_source(Adapter::Calibre).as_deref() == Some(path) {
        return;
    }

    let book = path.to_path_buf();
    WORKER.request(move || {
        // Outcome is only cache state (page or refusal mark); nothing is returned or sent. The
        // inner `catch_unwind` is redundant with `supervisor::Worker::run`'s own, kept as in the
        // other adapters so one book's panic cannot end the conversion thread.
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| convert(&book)));
    });
}

/// Single conversion thread; its one-slot queue holds the newest book waiting behind the current
/// conversion. `on_idle` is `None` (nothing runs between conversions).
static WORKER: Lazy<Worker> = Lazy::new(|| Worker::new(None));

/// Convert `source` to a PDF and keep it as the book's page.
/// CONTRACT: any failure (no program, no stage folder, `run` returned `None`) leaves a refusal
/// mark (`document_cache::refuse`) instead of a page.
fn convert(source: &Path) {
    let Some(program) = converter() else {
        return;
    };
    let Some(stage) = stage_folder() else {
        document_cache::refuse(source, ENGINE_NAME);
        return;
    };

    // Fresh stage per run: anything a previous run left is deleted, a fresh folder is created,
    // and only the exact `written` path is read back.
    std::fs::remove_dir_all(&stage).ok();
    if std::fs::create_dir_all(&stage).is_err() {
        document_cache::refuse(source, ENGINE_NAME);
        return;
    }

    let written = stage.join("page.pdf");
    let Some(page) = run(&program, source, &written) else {
        let _ = std::fs::remove_dir_all(&stage);
        document_cache::refuse(source, ENGINE_NAME);
        return;
    };

    document_cache::store(source, ENGINE_NAME, PageKind::Pdf, &page);
    let _ = std::fs::remove_dir_all(&stage);
}

/// Run `ebook-convert <source> <written>` on one book and return the bytes of the PDF it wrote,
/// or `None` when it produced none.
/// CONTRACT: `written` is an app-chosen path (`stage/page.pdf`), never derived from the book's
/// name. `supervisor::wait` only proves the process exited before `engine_give_up()` (exit status
/// is not inspected); the output file must exist, fit `decode_budget_bytes()`, and start with
/// `%PDF-` (5-byte magic) to count as converted.
fn run(program: &Path, source: &Path, written: &Path) -> Option<Vec<u8>> {
    let mut child = supervisor::hidden_command(program)
        .arg(source)
        .arg(written)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .ok()?;

    // `engine_processes::record`: adopt the child into the app's job and persist image + pid +
    // creation time so `supervisor::end_hung` or the next run's reaper can verify and end it.
    crate::app::engine_processes::record(ENGINE_IMAGE, child.id());

    // Publish the in-flight source + pid so other threads can ask `supervisor::running_source`
    // and `end_hung` while this thread waits.
    supervisor::begin(Adapter::Calibre, source, child.id());

    // Same `engine_give_up()` bound callers use through `end_hung`: a slow conversion and a hung
    // engine look identical from outside, so elapsed time is the only discriminator.
    let converted = supervisor::wait(&mut child, engine_give_up(), CONVERSION_POLL).is_some();

    supervisor::stop(Adapter::Calibre);
    crate::app::engine_processes::forget(child.id());

    if !converted {
        return None;
    }

    // Trust only the file written: missing, over `decode_budget_bytes()`, or lacking `%PDF-` all
    // mean "not converted" (a scanned book's PDF can exceed the decode budget).
    let page = supervisor::read_file_within_budget(written, decode_budget_bytes())?;
    page.starts_with(b"%PDF-").then_some(page)
}

/// Staging folder for conversions: `<temp>/rust-hover-preview/calibre`
/// (`document_cache::temp_folder`). `convert` removes it before and after every run; a leftover
/// from a killed process is cleared at the next run's start.
fn stage_folder() -> Option<PathBuf> {
    Some(document_cache::temp_folder().join("calibre"))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// With `calibre_extensions` set to `DEFAULT_CALIBRE_EXTENSIONS`, `is_engine_ebook` accepts
    /// ebook names and rejects other kinds' names.
    /// GOTCHA: mutates the process-global `crate::CONFIG` and never restores it.
    #[test]
    fn asks_about_the_books_its_own_list_names() {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.calibre_extensions = crate::formats::text_formats::sanitize_extension_list(
                crate::formats::calibre_formats::DEFAULT_CALIBRE_EXTENSIONS,
            );
        }

        for name in [
            "book.epub",
            "book.mobi",
            "book.azw3",
            "book.fb2",
            "book.djvu",
        ] {
            assert!(
                crate::formats::calibre_formats::is_engine_ebook(Path::new(name)),
                "`{name}` is one of the engine's books"
            );
        }

        for name in ["photo.png", "report.docx", "notes.txt", "archive.zip"] {
            assert!(
                !crate::formats::calibre_formats::is_engine_ebook(Path::new(name)),
                "`{name}` is another kind's, and the engine is not asked about it"
            );
        }
    }

    /// `ENGINE_NAME` is `"calibre"` and differs from the Office engine names, so `document_cache::key`
    /// never maps a Calibre page and an Office page of the same file to the same name.
    #[test]
    fn keeps_its_pages_under_its_own_name() {
        assert_eq!(ENGINE_NAME, "calibre");
        assert_ne!(
            ENGINE_NAME,
            crate::config::config::OfficeEngine::MicrosoftOffice.as_str()
        );
        assert_ne!(
            ENGINE_NAME,
            crate::config::config::OfficeEngine::LibreOffice.as_str()
        );
    }
}
