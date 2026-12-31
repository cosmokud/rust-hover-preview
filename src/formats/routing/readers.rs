//! Reader availability: [`chain`] narrowed to the current machine and run.
//!
//! Split from `src/formats/routing.rs` because `chain` is per kind while availability is per
//! machine/run (install checks, registry reads, per-file refusal marks). Parent re-exports
//! [`Reader`] and [`readers_for`] as `crate::formats::routing::{Reader, readers_for}`.
//!
//! INVARIANT: `readers_for` must answer even if the caller already holds `CONFIG` (a re-lock on
//! the non-reentrant mutex would deadlock), pinned by
//! `src/formats/routing/tests.rs::narrowing_a_chain_under_the_held_lock_answers_rather_than_deadlocks`.
//! Pass `&AppConfig` down and use `*_available_in`/`available_for`; never call an `available()`
//! that re-locks `CONFIG`. Production callers snapshot `AppConfig` under one short `CONFIG` lock
//! and drop the guard before routing (`src/ui/preview_window/engine_render.rs::request_engine_render`;
//! `src/ui/preview_window/pin_walk.rs::ask_the_planner` for `answer_pin_job`'s
//! `pin_navigation::list_for` walk), so none holds it across this call today.

use super::chain;
use crate::config::config::{AppConfig, OfficeEngine, PreviewType};
use crate::engines::{
    calibre_render, cli_office_render, imagemagick_render, libreoffice_render, peazip_render,
    webview_preview,
};
use crate::formats::{codecs, f3d_render, office_formats};
use std::path::Path;

/// Readers in [`chain`] order that are installed and can answer for `path` on this machine.
///
/// CONTRACT: result is a subsequence of [`chain`](super::chain) (same order, never reordered);
/// drops unavailable readers and any reader with a per-file refusal mark (`refused`/`refused_in`
/// where exposed; `src/formats/f3d_render.rs::refused` is always false). The caller walks the result in order;
/// the first reader that requests work is the one waited on
/// (`src/ui/preview_window/engine_render.rs::request_engine_render`).
///
/// Does not test whether a page/listing/picture is already cached: each `request_*` in
/// `src/ui/preview_window/engine_render.rs` re-checks its `*_is_due` against the cache.
///
/// `config` is passed in rather than locked here: renderer paths/engine choices are configuration
/// fields (`config.ffmpeg_path`, `config.f3d_path`, `office_engine`/`office_fallback`), and the
/// caller supplies a snapshot (`request_engine_render` clones `CONFIG` under one short lock and
/// drops the guard before routing); see `src/engines/cli_office_render.rs::available_in`.
pub fn readers_for(kind: PreviewType, path: &Path, config: &AppConfig) -> Vec<Reader> {
    chain(kind)
        .iter()
        .copied()
        .filter(|reader| can_answer(*reader, path, config))
        .collect()
}

/// Whether `reader` is installed and has not refused `path`; criteria are per reader below.
fn can_answer(reader: Reader, path: &Path, config: &AppConfig) -> bool {
    match reader {
        // This app's own reader path is always present; whether it can read `path` is settled
        // per file by `src/formats/native_formats.rs::job_for`.
        Reader::Native => true,

        // Office automation: `app_installed(path)` = family's app (via
        // `src/formats/office_formats.rs::app_for`) whose ProgID is registered
        // (`src/formats/codecs.rs::prog_id_installed`); per file, not per engine.
        Reader::Office => office_formats::app_installed(path),

        // Render-engine slot chosen by `src/formats/office_formats.rs::OfficeEngine::for_document`:
        // - `Some(LibreOffice)` or `None` (name not in `[office]` or excluded, e.g. `[libre]`-only):
        //   LibreOffice `available_in(config) && !refused_in(config, path)`;
        // - `Some(engine)` with `engine.is_cli()` (ONLYOFFICE, WordCraft, GridCraft, DeckCraft):
        //   `src/engines/cli_office_render.rs::available_in`/`refused_in`;
        // - `Some(MicrosoftOffice)` also falls to the LibreOffice arm (it is the fallback reader
        //   after `Reader::Office`).
        Reader::LibreOffice => {
            let chosen = OfficeEngine::for_document(
                config,
                config.office_engine,
                config.office_fallback,
                path,
            );

            match chosen {
                Some(OfficeEngine::LibreOffice) => {
                    libreoffice_render::available_in(config)
                        && !libreoffice_render::refused_in(config, path)
                }
                Some(engine) if engine.is_cli() => {
                    cli_office_render::available_in(config, engine)
                        && !cli_office_render::refused_in(config, path, engine)
                }
                _ => {
                    libreoffice_render::available_in(config)
                        && !libreoffice_render::refused_in(config, path)
                }
            }
        }
        Reader::ImageMagick => {
            imagemagick_render::available() && !imagemagick_render::refused(path)
        }
        // Per name, not per engine: `src/formats/peazip_formats.rs::Backend::of` routes `arc`, `zpaq`,
        // `zst`/`tzst`/`zstd`, `br`, `bcm`, `lpaq8` to tools beside the console archiver;
        // `available_for` checks that routed tool (br/bcm/lpaq8 are single-stream, no listing).
        Reader::PeaZip => peazip_render::available_for(path) && !peazip_render::refused(path),
        Reader::Calibre => calibre_render::available() && !calibre_render::refused(path),
        // Sole reader of `PreviewType::Models`; `refused` is always false (f3d 4.0.1 was
        // measured to open every listed extension; `src/formats/model_formats.rs::claims_content` filters).
        // INVARIANT: `available_in(config)`, not `available()`: `available()` locks `CONFIG`
        // itself and would deadlock a caller that already holds it (the `readers_for` no-re-lock
        // contract above).
        Reader::F3d => f3d_render::available_in(config) && !f3d_render::refused(path),

        // FFmpeg's `ffplay` when installed and not disabled (`RHP_DISABLE_FFMPEG`/`DISABLE_FFMPEG`;
        // see `src/formats/codecs.rs::ffplay_available_in`). Chains: `Videos` = `[Ffmpeg, Native]`,
        // `Audio` = `[Native, Ffmpeg]` (`src/formats/routing.rs::chain`).
        Reader::Ffmpeg => codecs::ffplay_available_in(config),

        // WebView2 runtime present (`src/engines/webview_preview/api.rs::is_available`, no path filter and no
        // failure-cooldown check of `can_draw`). Per-file job is picked elsewhere:
        // `src/formats/native_formats.rs::drawing_job` (SVG vs metafile/EPS) and `job_for`.
        // GOTCHA: `chain(Vector)` therefore includes WebView2 for a metafile/EPS path too.
        Reader::WebView2 => webview_preview::is_available(),
    }
}

/// One reader of a file: a reader of this app's own, or an engine this app drives.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Reader {
    /// This app's own reader path: picture decoders, text/archive/comic/PDF readers, PSD/
    /// project/EPS/metafile replay, Media Foundation playback, and browser handoff specs.
    /// Per-file job: `src/formats/native_formats.rs::job_for`.
    Native,
    /// Office application's COM automation (`Word.Application` etc.); owner family via
    /// `src/formats/office_formats.rs::app_for`.
    Office,
    /// Render-engine slot: LibreOffice or chosen CLI Office converter
    /// (`src/engines/cli_office_render.rs`), whichever `OfficeEngine::for_document` picks.
    LibreOffice,
    /// Installed image converter (`src/engines/imagemagick_render.rs`): develops pictures neither
    /// in-app/WIC readers open (e.g. camera raw without codec); second reader after `Native` in
    /// `PreviewType::Images` (`src/formats/routing.rs::chain`). See `src/formats/magick_formats.rs`.
    ImageMagick,
    /// Installed PeaZip tool (`src/engines/peazip_render.rs`) listing containers no in-app reader opens.
    PeaZip,
    /// Installed Calibre `ebook-convert` (`src/engines/calibre_render.rs`): converts a book no
    /// in-app reader opens to a PDF page.
    Calibre,
    /// Installed f3d (`src/formats/f3d_render.rs`): draws a model in its own window; sole reader
    /// of `PreviewType::Models`.
    F3d,
    /// FFmpeg's `ffplay` where installed: preferred over `Native` for `Videos`, fallback after
    /// `Native` for `Audio`.
    Ffmpeg,
    /// WebView2 runtime: draws SVG documents and font specimens; HTML pages go through the Text
    /// path (`src/engines/webview_preview/api.rs::draws`).
    WebView2,
}
