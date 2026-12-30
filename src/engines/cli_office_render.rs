//! Office documents rendered by a command-line converter.
//!
//! Scope: ONLYOFFICE's Document Builder and the three ArtCraft CLIs (WordCraft, GridCraft and
//! DeckCraft, one per Office family). All four are converters, not applications: each reads a
//! document, writes a PDF and exits, so they share this one implementation and differ only in
//! the program, install locations and arguments (`exe_name`, `engine_folder`, `candidates`,
//! `artcraft_args`, `onlyoffice_script`).
//!
//! CONTRACT: nothing is bundled or linked; the engine is the user's own installation, run as the
//! user runs it. A conversion is a launch, so a page is converted once per document+version+
//! engine and kept in `document_cache` (see `artifact_engine`, `document_cache::key`). One
//! conversion runs at a time (`WORKER` single thread + `CONVERTING` lock).
//!
//! ORDER (`program_in`): an existing pointed-at path, then `detected_program` (`candidates`
//! install folders, then `PATH`). A vanished pointed-at path is ignored, not fatal: the detected
//! install answers instead and the tray marks it missing (`src/shell/tray/commands/setters.rs`).

use crate::config::config::{engine_give_up, AppConfig, OfficeEngine};
use crate::engines::document_cache::{self, Page, PageKind};
use crate::engines::supervisor::{self, Worker};
use crate::CONFIG;
use directories::BaseDirs;
use once_cell::sync::Lazy;
use std::path::{Path, PathBuf};
use std::process::Stdio;
use std::sync::Mutex;
use std::time::Duration;

/// Poll interval of the give-up wait (`supervisor::wait`).
const CONVERSION_POLL: Duration = Duration::from_millis(100);

/// Single conversion thread shared by all CLI engines; its one-slot queue holds the newest
/// document waiting behind the current conversion. `on_idle` is `None`.
static WORKER: Lazy<Worker> = Lazy::new(|| Worker::new(None));

/// One-conversion seat held across `rendered`/`rendered_whole_for_hover` (poisoned lock ->
/// conversion skipped); `discard_a_leftover_stage` `try_lock`s it to stand down while converting.
static CONVERTING: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));

/// Delete the stage tree a previous run left behind (`workspace()/stage`) unless a conversion is
/// in progress (`CONVERTING::try_lock` fails); caller `document_cache::discard_leftovers` (tray
/// start, `src/main.rs`).
pub(crate) fn discard_a_leftover_stage() {
    if CONVERTING.try_lock().is_err() {
        return;
    }

    let Some(folder) = workspace() else {
        return;
    };

    let _ = std::fs::remove_dir_all(folder.join("stage"));
}

/// Executable file name for a CLI engine (`""` for non-CLI engines).
fn exe_name(engine: OfficeEngine) -> &'static str {
    match engine {
        OfficeEngine::OnlyOffice => "docbuilder.exe",
        OfficeEngine::WordCraft => "wordcraft-cli.exe",
        OfficeEngine::GridCraft => "gridcraft-cli.exe",
        OfficeEngine::DeckCraft => "deckcraft-cli.exe",
        _ => "",
    }
}

/// Portable folder name beside `config.ini` for `engine` (`""` for non-CLI engines).
fn engine_folder(engine: OfficeEngine) -> &'static str {
    match engine {
        OfficeEngine::OnlyOffice => "onlyoffice",
        OfficeEngine::WordCraft => "wordcraft",
        OfficeEngine::GridCraft => "gridcraft",
        OfficeEngine::DeckCraft => "deckcraft",
        _ => "",
    }
}

/// Trimmed user-pointed path from `config` for `engine`; blank or non-CLI -> `None`.
fn manual_path(config: &AppConfig, engine: OfficeEngine) -> Option<PathBuf> {
    let path = match engine {
        OfficeEngine::OnlyOffice => &config.onlyoffice_path,
        OfficeEngine::WordCraft => &config.wordcraft_path,
        OfficeEngine::GridCraft => &config.gridcraft_path,
        OfficeEngine::DeckCraft => &config.deckcraft_path,
        _ => return None,
    };

    let path = path.trim();
    (!path.is_empty()).then(|| PathBuf::from(path))
}

/// Install locations probed for `engine`'s program in order; `detected_program` takes the first
/// existing file. ORDER: `<config.ini dir>/<engine_folder>/<exe>`; per-user ONLYOFFICE
/// (`Programs/ONLYOFFICE/DocumentBuilder`) or ArtCraft trio (`Programs/ArtCraft/<label>`,
/// `engine.label()`) under `%LOCALAPPDATA%` (fallback `BaseDirs::data_local_dir`); then the same
/// suffix under each `program_files()` root.
fn candidates(engine: OfficeEngine) -> Vec<PathBuf> {
    let name = exe_name(engine);
    let mut found = Vec::new();

    if let Some(folder) =
        AppConfig::config_path().and_then(|path| path.parent().map(Path::to_path_buf))
    {
        found.push(folder.join(engine_folder(engine)).join(name));
    }

    let local_app_data = std::env::var_os("LOCALAPPDATA")
        .map(PathBuf::from)
        .or_else(|| BaseDirs::new().map(|dirs| dirs.data_local_dir().to_path_buf()));

    match engine {
        OfficeEngine::OnlyOffice => {
            if let Some(folder) = local_app_data.as_ref() {
                found.push(
                    folder
                        .join("Programs")
                        .join("ONLYOFFICE")
                        .join("DocumentBuilder")
                        .join(name),
                );
            }
            for root in program_files() {
                found.push(root.join("ONLYOFFICE").join("DocumentBuilder").join(name));
            }
        }
        OfficeEngine::WordCraft | OfficeEngine::GridCraft | OfficeEngine::DeckCraft => {
            // ArtCraft installers: `%LOCALAPPDATA%\Programs\ArtCraft\<label>` per-user, or
            // `<ProgramFiles>\ArtCraft\<label>` all-users; folder name is `engine.label()`.
            let app = engine.label();
            if let Some(folder) = local_app_data.as_ref() {
                found.push(
                    folder
                        .join("Programs")
                        .join("ArtCraft")
                        .join(app)
                        .join(name),
                );
            }
            for root in program_files() {
                found.push(root.join("ArtCraft").join(app).join(name));
            }
        }
        _ => {}
    }

    found
}

/// `Program Files` roots named by the environment, in order: `ProgramW6432` (64-bit),
/// `ProgramFiles`, `ProgramFiles(x86)` (32-bit); unset vars skipped, duplicates removed.
fn program_files() -> Vec<PathBuf> {
    let mut roots = Vec::new();

    for name in ["ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"] {
        if let Some(root) = std::env::var_os(name).map(PathBuf::from) {
            if !roots.contains(&root) {
                roots.push(root);
            }
        }
    }

    roots
}

/// First `<folder>/<name>` that is an existing file along `PATH`.
fn on_path(name: &str) -> Option<PathBuf> {
    let path = std::env::var_os("PATH")?;

    std::env::split_paths(&path)
        .map(|folder| folder.join(name))
        .find(|candidate| candidate.is_file())
}

/// Program `engine` runs under `config`: the pointed-at path when it still exists as a file,
/// else `detected_program`. Non-CLI engine -> `None`.
pub fn program_in(config: &AppConfig, engine: OfficeEngine) -> Option<PathBuf> {
    if !engine.is_cli() {
        return None;
    }

    if let Some(manual) = manual_path(config, engine) {
        if manual.is_file() {
            return Some(manual);
        }
    }

    detected_program(engine)
}

/// Program the machine itself offers for `engine`, ignoring user config: first existing file in
/// `candidates`, else `exe_name` on `PATH`. Non-CLI engine -> `None`.
/// XREF: shown by the tray's detection rows (`src/shell/tray/submenus.rs`).
pub fn detected_program(engine: OfficeEngine) -> Option<PathBuf> {
    if !engine.is_cli() {
        return None;
    }

    candidates(engine)
        .into_iter()
        .find(|candidate| candidate.is_file())
        .or_else(|| on_path(exe_name(engine)))
}

/// [`program_in`] against `CONFIG`; poisoned lock -> `None`.
pub fn program(engine: OfficeEngine) -> Option<PathBuf> {
    CONFIG
        .lock()
        .ok()
        .and_then(|config| program_in(&config, engine))
}

/// Whether `program_in(config, engine)` is `Some`.
pub fn available_in(config: &AppConfig, engine: OfficeEngine) -> bool {
    program_in(config, engine).is_some()
}

/// Whether `program(engine)` is `Some` (reads `CONFIG`).
pub fn available(engine: OfficeEngine) -> bool {
    program(engine).is_some()
}

/// Whether `engine`'s hover is a ranged first page with the whole document kept apart under the
/// `-full` name (`document_cache::whole_engine`). Delegates to `OfficeEngine::ranges_hover`: true
/// for LibreOffice and the ArtCraft trio; false for OnlyOffice (no page selection; one conversion
/// is both), MicrosoftOffice, and the aggregate `ArtCraft` choice.
fn ranges_hover(engine: OfficeEngine) -> bool {
    engine.ranges_hover()
}

/// Cache engine name for an artifact of `engine`: `document_cache::whole_engine` (`<name>-full`)
/// when `whole` and the hover is ranged, else the engine's own name (OnlyOffice's whole document
/// stays under its own name).
fn artifact_engine(engine: OfficeEngine, whole: bool) -> String {
    if whole && ranges_hover(engine) {
        document_cache::whole_engine(engine.as_str())
    } else {
        engine.as_str().to_owned()
    }
}

/// Whether a hover of `engine` asks for the whole document in one conversion instead of its
/// ranged first page: `engine.is_cli() && ranges_hover(engine)` (the ArtCraft trio) and a pin of
/// the document would start in Full Mode (`AppConfig::pinned_document_starts_full`: `pdf_full_mode`
/// and either `solo_pin_mode` or not `only_a_hand_invoked_pin_is_available()`).
/// WHY: one conversion answers both — the hover draws page 1 of the whole PDF and the pin opens
/// the same kept artifact without a second launch; a page-only hover would commission another
/// conversion of a document the engine lays out in full anyway.
/// Not the whole story for condensing — `hover_asks_whole_for` adds the family filter. OnlyOffice
/// (one whole conversion) and MicrosoftOffice (page export) are not ranged; LibreOffice and the
/// aggregate `ArtCraft` choice are not `is_cli()`.
fn hover_asks_whole_in(config: &AppConfig, engine: OfficeEngine) -> bool {
    engine.is_cli() && ranges_hover(engine) && config.pinned_document_starts_full()
}

/// [`hover_asks_whole_in`] for `path`, excluding every family `office_condense::family_of`
/// covers (non-`None`).
/// WHY: a condensable Office hover uses the condensed first page; asking whole would bypass
/// condensing and make the hover pay for every slide/sheet/page, while a Full Mode pin
/// commissions the whole document on take-up only if needed.
fn hover_asks_whole_for(config: &AppConfig, path: &Path, engine: OfficeEngine) -> bool {
    hover_asks_whole_in(config, engine)
        && crate::engines::office_condense::family_of(path).is_none()
}

/// [`hover_asks_whole_for`] under `CONFIG`; poisoned lock -> `false`.
fn hover_asks_whole(path: &Path, engine: OfficeEngine) -> bool {
    CONFIG
        .lock()
        .map(|config| hover_asks_whole_for(&config, path, engine))
        .unwrap_or(false)
}

/// Kept hover page for this version of `path` under `engine`, usable (`usable`: opens and starts
/// with `%PDF-`).
///
/// CONTRACT: tries the engine's own key first; for a CLI ranged engine (`engine.is_cli() &&
/// ranges_hover(engine)`, i.e. the ArtCraft trio) falls back to the `-full` artifact
/// (`artifact_engine(engine, true)`), whose page 1 is the hover page. Own ranged page wins when
/// both are usable. Does not consult Full Mode / `hover_asks_whole_in`.
pub fn rendered_page(path: &Path, engine: OfficeEngine) -> Option<PathBuf> {
    if let Some(page) = document_cache::page(path, engine.as_str()) {
        if usable(&page) {
            return Some(page.path);
        }
    }

    if engine.is_cli() && ranges_hover(engine) {
        if let Some(page) = document_cache::page(path, &artifact_engine(engine, true)) {
            if usable(&page) {
                return Some(page.path);
            }
        }
    }

    None
}

/// Kept whole-document artifact for this version of `path`, usable (`usable`).
/// CONTRACT: for CLI engines only (`pdf_viewer::whole_pdf_is_present` gates `engine.is_cli()`);
/// ranged engines (ArtCraft trio) read the `-full` key `artifact_engine(engine, true)`; non-ranged
/// OnlyOffice returns `rendered_page` (its one conversion is already the whole document under the
/// engine's own name). MicrosoftOffice/LibreOffice have their own modules (`office_render`,
/// `libreoffice_render`) and must not be passed here.
pub fn whole_rendered_page(path: &Path, engine: OfficeEngine) -> Option<PathBuf> {
    if !ranges_hover(engine) {
        return rendered_page(path, engine);
    }

    let page = document_cache::page(path, &artifact_engine(engine, true))?;

    usable(&page).then_some(page.path)
}

/// Whether this engine has already turned this version of `path` down under `config`: no usable
/// hover page (`rendered_page`) and no conversion that could answer it still pending.
/// CONTRACT: when `hover_asks_whole_for(config, path, engine)` (Full-Mode one-conversion hover),
/// BOTH the `-full` artifact and the engine's own ranged name must be refused; a whole refusal
/// alone leaves the ranged first-page fallback to try (`rendered_whole_for_hover`). A usable
/// hover page (own or `-full` fallback) makes this `false` first.
pub fn refused_in(config: &AppConfig, path: &Path, engine: OfficeEngine) -> bool {
    if rendered_page(path, engine).is_some() {
        return false;
    }

    let first_page_turned_down = document_cache::refused(path, engine.as_str());
    if hover_asks_whole_for(config, path, engine) {
        first_page_turned_down && document_cache::refused(path, &artifact_engine(engine, true))
    } else {
        first_page_turned_down
    }
}

/// [`refused_in`] under `CONFIG`; poisoned lock falls back to `document_cache::refused` for the
/// engine's own name only.
pub fn refused(path: &Path, engine: OfficeEngine) -> bool {
    match CONFIG.lock() {
        Ok(config) => refused_in(&config, path, engine),
        Err(_) => document_cache::refused(path, engine.as_str()),
    }
}

/// Whether the whole artifact for this version of `path` is refused: ranged engines read
/// `document_cache::refused` for the `-full` key only; non-ranged engines delegate to `refused`
/// (their own key is the whole document).
/// XREF: `src/engines/pdf_viewer.rs::whole_pdf_was_refused` / `whole_pdf_is_owed` — a pin waits on
/// this and keeps standing on the hover page when it is `true`.
pub fn whole_refused(path: &Path, engine: OfficeEngine) -> bool {
    if !ranges_hover(engine) {
        return refused(path, engine);
    }

    document_cache::refused(path, &artifact_engine(engine, true))
}

/// Queue a hover conversion for `path` on `WORKER`; returns without waiting.
/// CONTRACT: `hover_asks_whole(path, engine)` routes to `request_whole_for_hover` (Full-Mode pin,
/// ranged CLI engine, non-condensable family; see `hover_asks_whole_for`); otherwise
/// `request_artifact(path, engine, false)` asks for the ranged first page, condensed where
/// `office_condense` can. Callers poll `rendered_page` / `refused`.
pub fn request(path: &Path, engine: OfficeEngine) {
    if hover_asks_whole(path, engine) {
        request_whole_for_hover(path, engine);
    } else {
        request_artifact(path, engine, false);
    }
}

/// Queue `rendered_whole_for_hover` on `WORKER` (one conversion for hover + pin); no-op unless
/// `engine.is_cli()`, `available(engine)`, and neither a usable hover page nor a refusal exists.
fn request_whole_for_hover(path: &Path, engine: OfficeEngine) {
    if !engine.is_cli() || !available(engine) {
        return;
    }
    if rendered_page(path, engine).is_some() || refused(path, engine) {
        return;
    }

    let document = path.to_path_buf();
    WORKER.request(move || {
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            rendered_whole_for_hover(&document, engine);
        }));
    });
}

/// Queue the whole-document conversion for a pin (`request_artifact(path, engine, true)`),
/// cached under `artifact_engine(engine, true)` (the engine's own name when not ranged).
/// XREF: `src/engines/pdf_viewer.rs::request_the_whole_pdf` for CLI engines.
pub fn request_whole(path: &Path, engine: OfficeEngine) {
    request_artifact(path, engine, true);
}

/// Shared pin/hover queue gate: no-op for a non-CLI engine, missing program, usable kept
/// artifact (`whole_rendered_page` / `rendered_page`), or matching refusal; else queues
/// `rendered` on `WORKER` with `whole`.
fn request_artifact(path: &Path, engine: OfficeEngine, whole: bool) {
    if !engine.is_cli() || !available(engine) {
        return;
    }
    let kept = if whole {
        whole_rendered_page(path, engine)
    } else {
        rendered_page(path, engine)
    };
    if kept.is_some() || (whole && whole_refused(path, engine)) || (!whole && refused(path, engine))
    {
        return;
    }

    let document = path.to_path_buf();
    WORKER.request(move || {
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            rendered(&document, engine, whole);
        }));
    });
}

/// One-conversion hover for a ranged CLI engine whose pins start in Full Mode: convert the whole
/// document first under its `-full` name, falling back to the ranged first page under the
/// engine's own name when the whole conversion is refused.
/// ORDER: (1) `-full` conversion unless already refused; failure marks it refused; (2) own ranged
/// conversion unless already refused; failure marks it refused. Page/refusal checks repeat after
/// taking `CONVERTING` (conversion seat; poisoned -> `None`).
/// WHY: a whole refusal alone must not hide a drawable first page; a pin reads `whole_refused`
/// and keeps the hover page (`src/engines/pdf_viewer.rs::whole_pdf_is_owed`).
fn rendered_whole_for_hover(path: &Path, engine: OfficeEngine) -> Option<PathBuf> {
    if let Some(kept) = rendered_page(path, engine) {
        return Some(kept);
    }
    let whole_name = artifact_engine(engine, true);
    let both_turned_down = || {
        document_cache::refused(path, engine.as_str()) && document_cache::refused(path, &whole_name)
    };
    if both_turned_down() {
        return None;
    }

    let program = program(engine)?;
    let _seat = CONVERTING.lock().ok()?;

    if let Some(kept) = rendered_page(path, engine) {
        return Some(kept);
    }
    if both_turned_down() {
        return None;
    }

    if !document_cache::refused(path, &whole_name) {
        if let Some(page) = convert(&program, path, engine, true) {
            return Some(page.path);
        }
        document_cache::refuse(path, &whole_name);
    }

    if !document_cache::refused(path, engine.as_str()) {
        if let Some(page) = convert(&program, path, engine, false) {
            return Some(page.path);
        }
        document_cache::refuse(path, engine.as_str());
    }

    None
}

/// Draw and keep the artifact `whole` (`false` = ranged first page, `true` = whole document) for
/// `path` if it is not already cached or refused.
/// CONTRACT: each artifact is cached/refused under its own `artifact_engine(engine, whole)` key,
/// so a whole failure never refuses the hover's first page. ORDER: checks run twice — before and
/// after taking `CONVERTING` (poisoned -> `None`) — so a page that landed while waiting is not
/// drawn again.
fn rendered(path: &Path, engine: OfficeEngine, whole: bool) -> Option<PathBuf> {
    let program = program(engine)?;
    let kept = if whole {
        whole_rendered_page(path, engine)
    } else {
        rendered_page(path, engine)
    };
    if kept.is_some() {
        return kept;
    }
    let turned_down = if whole {
        whole_refused(path, engine)
    } else {
        refused(path, engine)
    };
    if turned_down {
        return None;
    }

    let _seat = CONVERTING.lock().ok()?;
    let kept = if whole {
        whole_rendered_page(path, engine)
    } else {
        rendered_page(path, engine)
    };
    if kept.is_some() {
        return kept;
    }
    let turned_down = if whole {
        whole_refused(path, engine)
    } else {
        refused(path, engine)
    };
    if turned_down {
        return None;
    }

    let Some(page) = convert(&program, path, engine, whole) else {
        document_cache::refuse(path, &artifact_engine(engine, whole));
        return None;
    };

    Some(page.path)
}

/// Whether `page.path` opens and starts with `%PDF-` (first 5 bytes).
fn usable(page: &Page) -> bool {
    let Ok(mut file) = std::fs::File::open(&page.path) else {
        return false;
    };
    let mut header = [0u8; 5];
    std::io::Read::read_exact(&mut file, &mut header).is_ok() && &header == b"%PDF-"
}

/// Converters' working folder: `<data_root>/cli-office` in a portable run
/// (`crate::paths::data_root`), else `%LOCALAPPDATA%/rust-hover-preview/cli-office`
/// (`BaseDirs::data_local_dir`); `None` if neither is available.
fn workspace() -> Option<PathBuf> {
    if let Some(portable) = crate::paths::data_root() {
        return Some(portable.join("cli-office"));
    }
    Some(
        BaseDirs::new()?
            .data_local_dir()
            .join("rust-hover-preview")
            .join("cli-office"),
    )
}

/// Convert `source` to a PDF and keep it under `artifact_engine(engine, whole)`.
/// ORDER: fresh stage `<workspace>/stage/<engine>` (`TempDirGuard`); condense only for a ranged
/// hover page (`!whole && ranges_hover(engine)`); run `convert_attempt`; on condensed-copy
/// failure rebuild the stage and retry once with the original before refusing.
/// CONTRACT: hover asks the ArtCraft trio for page/slide/sheet 1 only (`artcraft_args`); a pin
/// asks for the whole document under `-full` (`artifact_engine`). CALLER: must hold `CONVERTING`.
fn convert(program: &Path, source: &Path, engine: OfficeEngine, whole: bool) -> Option<Page> {
    let folder = workspace()?;
    let stage = folder.join("stage").join(engine.as_str());
    std::fs::remove_dir_all(&stage).ok();
    std::fs::create_dir_all(&stage).ok()?;
    let _stage_guard = supervisor::TempDirGuard::new(stage.clone());

    // Condense only for a ranged hover page: whole conversions and OnlyOffice (one conversion
    // is also the pin's whole document) must use the original, because the kept artifact is
    // opened as the whole document later (`office_condense::prepare_for_request`).
    let condensed = crate::engines::office_condense::family_of(source).and_then(|family| {
        crate::engines::office_condense::prepare_for_request(
            source,
            family,
            &stage,
            whole || !ranges_hover(engine),
        )
    });
    let mut condensed_guard = condensed
        .as_ref()
        .map(|path| supervisor::TempFileGuard::new(path.clone()));

    let mut page = convert_attempt(
        program,
        condensed.as_deref().unwrap_or(source),
        engine,
        whole,
        &stage,
    );

    // A condensed copy the converter could not draw is the synthetic copy's failure, not the
    // document's: drop its guard, rebuild the stage, retry once with the original before refusing.
    if page.is_none() && condensed.is_some() {
        drop(condensed_guard.take());
        std::fs::remove_dir_all(&stage).ok();
        std::fs::create_dir_all(&stage).ok()?;
        page = convert_attempt(program, source, engine, whole, &stage);
    }

    let page = page?;
    document_cache::store(
        source,
        &artifact_engine(engine, whole),
        PageKind::Pdf,
        &page,
    )
}

/// One converter run reading `input` (original or condensed copy): returns `stage/page.pdf`'s
/// bytes when it exists, fits `decode_budget_bytes()` and starts with `%PDF-`.
/// CONTRACT: key/refusal stay the original `source`'s (caller's job); `input` only changes what
/// is read. `supervisor::wait` is checked only for exiting before `engine_give_up()` (exit status
/// ignored); missing/oversized/non-PDF output -> `None`.
fn convert_attempt(
    program: &Path,
    input: &Path,
    engine: OfficeEngine,
    whole: bool,
    stage: &Path,
) -> Option<Vec<u8>> {
    let output = stage.join("page.pdf");

    let mut command = supervisor::hidden_command(program);
    match engine {
        OfficeEngine::OnlyOffice => {
            // GOTCHA: Document Builder resolves its resources relative to its current directory,
            // so run it with `current_dir` = the program's install folder, not the app's.
            // CONTRACT: no page selection exists — one conversion is the whole document for
            // hover and pin alike.
            if let Some(folder) = program.parent() {
                command.current_dir(folder);
            }
            let script = stage.join("convert.js");
            std::fs::write(&script, onlyoffice_script(input, &output)).ok()?;
            command.arg(&script);
        }
        OfficeEngine::WordCraft | OfficeEngine::GridCraft | OfficeEngine::DeckCraft => {
            for argument in artcraft_args(engine, input, &output, whole) {
                command.arg(argument);
            }
        }
        _ => return None,
    }

    let mut child = command
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .ok()?;

    // `engine_processes::record` adopts it into the app's job and persists image+pid+creation so
    // the reaper/`terminate_all_owned` can verify and end it (`forget` below on exit). CLI office
    // has no `supervisor::Adapter` entry, so `supervisor::wait`'s `engine_give_up()` bound (kills
    // child + descendants) is the only in-run give-up.
    crate::app::engine_processes::record(exe_name(engine), child.id());

    let drawn = supervisor::wait(&mut child, engine_give_up(), CONVERSION_POLL).is_some();

    crate::app::engine_processes::forget(child.id());

    if !drawn {
        return None;
    }

    let page =
        supervisor::read_file_within_budget(&output, crate::config::config::decode_budget_bytes())?;
    if !page.starts_with(b"%PDF-") {
        return None;
    }

    Some(page)
}

/// Arguments for an ArtCraft CLI writing `output` from `source`: ranged first page when
/// `whole=false` (DeckCraft slide 1, GridCraft sheet 0 active, WordCraft print page 1), whole
/// document when `whole=true` (GridCraft all sheets; WordCraft/DeckCraft `convert`).
/// CONTRACT: paths embedded in `--cmd` JSON are escaped with `js_string`; `convert` takes raw
/// paths.
fn artcraft_args(engine: OfficeEngine, source: &Path, output: &Path, whole: bool) -> Vec<String> {
    match engine {
        OfficeEngine::DeckCraft if !whole => vec![
            "run".to_owned(),
            "--in".to_owned(),
            source.to_string_lossy().into_owned(),
            "--cmd".to_owned(),
            format!(
                "file.export={{\"path\":{},\"format\":\"pdf\",\"slides\":\"1\"}}",
                js_string(output)
            ),
        ],
        OfficeEngine::GridCraft if !whole => vec![
            "run".to_owned(),
            "--in".to_owned(),
            source.to_string_lossy().into_owned(),
            "--cmd".to_owned(),
            // GOTCHA: export the active sheet, not "first": activate sheet 0 in the same run so
            // the export writes the first sheet's pages without laying out other sheets.
            "sheet.activate={\"sheet\":0}".to_owned(),
            "--cmd".to_owned(),
            format!(
                "file.exportPdf={{\"path\":{},\"sheets\":\"active\"}}",
                js_string(output)
            ),
        ],
        OfficeEngine::WordCraft if !whole => vec![
            "run".to_owned(),
            "--file".to_owned(),
            source.to_string_lossy().into_owned(),
            "--cmd".to_owned(),
            // GOTCHA: `file.exportPdf` silently ignores any page selection; `file.printPdf` is
            // the command that honors `"pages":"1"` for a hover page.
            format!(
                "file.printPdf={{\"path\":{},\"pages\":\"1\"}}",
                js_string(output)
            ),
        ],
        OfficeEngine::GridCraft => vec![
            // GOTCHA: `gridcraft-cli convert` writes only the active sheet, so whole workbooks
            // use `run` + `file.exportPdf {"sheets":"all"}` (honors each sheet's Page Setup).
            "run".to_owned(),
            "--in".to_owned(),
            source.to_string_lossy().into_owned(),
            "--cmd".to_owned(),
            format!(
                "file.exportPdf={{\"path\":{},\"sheets\":\"all\"}}",
                js_string(output)
            ),
        ],
        // Whole WordCraft/DeckCraft: `convert <in> <out>` infers the format from the output
        // extension (`.pdf` here): every page / every slide.
        _ => vec![
            "convert".to_owned(),
            source.to_string_lossy().into_owned(),
            output.to_string_lossy().into_owned(),
        ],
    }
}

/// Document Builder script: `OpenFile(source)`, `SaveFile("pdf", output)`, `CloseFile()`.
/// Paths go through `js_string` (Windows backslashes doubled; `"`, LF, CR escaped).
fn onlyoffice_script(source: &Path, output: &Path) -> String {
    format!(
        "builderJS.OpenFile({});\nbuilderJS.SaveFile(\"pdf\", {});\nbuilderJS.CloseFile();\n",
        js_string(source),
        js_string(output)
    )
}

/// `path` as a double-quoted JavaScript string literal, escaping `\`, `"`, LF and CR.
fn js_string(path: &Path) -> String {
    let text = path.to_string_lossy();

    let mut escaped = String::with_capacity(text.len() + 2);
    escaped.push('"');
    for character in text.chars() {
        match character {
            '\\' => escaped.push_str("\\\\"),
            '"' => escaped.push_str("\\\""),
            '\n' => escaped.push_str("\\n"),
            '\r' => escaped.push_str("\\r"),
            other => escaped.push(other),
        }
    }
    escaped.push('"');

    escaped
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `js_string` doubles backslashes and escapes `"`, LF and CR; unescaped paths would open
    /// the wrong file or none.
    #[test]
    fn writes_a_path_as_a_javascript_string() {
        assert_eq!(
            js_string(Path::new(r"C:\docs\report.docx")),
            r#""C:\\docs\\report.docx""#
        );
        assert_eq!(
            js_string(Path::new(r#"C:\docs\say "hi".docx"#)),
            r#""C:\\docs\\say \"hi\".docx""#
        );
        assert_eq!(
            js_string(Path::new("C:\\docs\\one\ntwo.docx")),
            r#""C:\\docs\\one\ntwo.docx""#
        );
    }

    /// `onlyoffice_script` contains `OpenFile(<escaped source>)` and
    /// `SaveFile("pdf", <escaped output>)`.
    #[test]
    fn asks_the_document_builder_for_a_pdf_of_the_document() {
        let script = onlyoffice_script(
            Path::new(r"C:\docs\report.docx"),
            Path::new(r"C:\stage\page.pdf"),
        );

        assert!(script.contains(r#"builderJS.OpenFile("C:\\docs\\report.docx");"#));
        assert!(script.contains(r#"builderJS.SaveFile("pdf", "C:\\stage\\page.pdf");"#));
    }

    /// `artcraft_args` per engine: hover asks page/slide/sheet 1 only (DeckCraft `file.export`
    /// `slides:"1"`, GridCraft `sheet.activate {"sheet":0}` + `file.exportPdf sheets:"active"`,
    /// WordCraft `file.printPdf pages:"1"`); whole asks WordCraft/DeckCraft `convert`, GridCraft
    /// `file.exportPdf sheets:"all"`.
    #[test]
    fn asks_the_artcraft_clis_for_a_first_page_for_a_hover_and_the_whole_for_a_pin() {
        let source = Path::new(r"C:\docs\book.xlsx");
        let output = Path::new(r"C:\stage\page.pdf");
        let escaped = r#""C:\\stage\\page.pdf""#;

        assert_eq!(
            artcraft_args(OfficeEngine::DeckCraft, source, output, false),
            [
                "run",
                "--in",
                r"C:\docs\book.xlsx",
                "--cmd",
                &format!("file.export={{\"path\":{escaped},\"format\":\"pdf\",\"slides\":\"1\"}}"),
            ],
            "a deck hover is its first slide"
        );
        assert_eq!(
            artcraft_args(OfficeEngine::GridCraft, source, output, false),
            [
                "run",
                "--in",
                r"C:\docs\book.xlsx",
                "--cmd",
                "sheet.activate={\"sheet\":0}",
                "--cmd",
                &format!("file.exportPdf={{\"path\":{escaped},\"sheets\":\"active\"}}"),
            ],
            "a workbook hover is its first sheet, activated in the same run"
        );
        assert_eq!(
            artcraft_args(OfficeEngine::WordCraft, source, output, false),
            [
                "run",
                "--file",
                r"C:\docs\book.xlsx",
                "--cmd",
                &format!("file.printPdf={{\"path\":{escaped},\"pages\":\"1\"}}"),
            ],
            "a document hover is its first page"
        );

        for engine in [OfficeEngine::WordCraft, OfficeEngine::DeckCraft] {
            assert_eq!(
                artcraft_args(engine, source, output, true),
                ["convert", r"C:\docs\book.xlsx", r"C:\stage\page.pdf"],
                "{engine:?} whole is the plain conversion"
            );
        }
        assert_eq!(
            artcraft_args(OfficeEngine::GridCraft, source, output, true),
            [
                "run",
                "--in",
                r"C:\docs\book.xlsx",
                "--cmd",
                &format!("file.exportPdf={{\"path\":{escaped},\"sheets\":\"all\"}}"),
            ],
            "a workbook pin is every sheet"
        );
    }

    /// `ranges_hover` is true for the ArtCraft trio and false for OnlyOffice; `artifact_engine`
    /// maps whole to `<engine>-full` only for ranged engines (OnlyOffice's whole keeps its own
    /// name).
    #[test]
    fn the_whole_document_is_kept_apart_where_the_hover_is_ranged() {
        for engine in [
            OfficeEngine::WordCraft,
            OfficeEngine::GridCraft,
            OfficeEngine::DeckCraft,
        ] {
            assert!(ranges_hover(engine), "{engine:?} ranges its hover");
            assert_eq!(artifact_engine(engine, false), engine.as_str());
            assert_eq!(
                artifact_engine(engine, true),
                format!("{}-full", engine.as_str()),
                "{engine:?} whole is kept apart from its hover"
            );
        }

        assert!(!ranges_hover(OfficeEngine::OnlyOffice));
        assert_eq!(
            artifact_engine(OfficeEngine::OnlyOffice, true),
            OfficeEngine::OnlyOffice.as_str(),
            "ONLYOFFICE's one conversion is the hover and the whole at once"
        );
    }

    /// Manual probe against installed ArtCraft CLIs (ignored test):
    /// `RHP_CLI_PROBE="deckcraft=<path>;gridcraft=<path>;wordcraft=<path>"`, then
    /// `cargo test -- --ignored --nocapture cli_conversion_probe`. For each engine=path pair it
    /// requests the hover then the whole artifact (`request` / `request_whole`), polls
    /// `rendered_page`/`whole_rendered_page` and `refused`/`whole_refused` up to 90 s, and prints
    /// byte size plus `/Count` values (expected hover = one page, whole = the document). Unknown
    /// engine names are skipped; engines with no installed program print and skip.
    #[test]
    #[ignore = "starts the installed ArtCraft CLIs for the files named in RHP_CLI_PROBE"]
    fn cli_conversion_probe() {
        let Ok(list) = std::env::var("RHP_CLI_PROBE") else {
            println!("set RHP_CLI_PROBE to engine=path pairs, separated by ';'");
            return;
        };

        for pair in list
            .split(';')
            .map(str::trim)
            .filter(|pair| !pair.is_empty())
        {
            let Some((name, file)) = pair.split_once('=') else {
                continue;
            };
            let engine = match name.trim() {
                "wordcraft" => OfficeEngine::WordCraft,
                "gridcraft" => OfficeEngine::GridCraft,
                "deckcraft" => OfficeEngine::DeckCraft,
                other => {
                    println!("{other}: not an ArtCraft engine name");
                    continue;
                }
            };
            let path = Path::new(file.trim());
            println!("\n--- {name} {} ---", path.display());

            if !available(engine) {
                println!("{name}: no program installed");
                continue;
            }

            let asked = |whole: bool, started: &std::time::Instant| {
                if whole {
                    request_whole(path, engine);
                } else {
                    request(path, engine);
                }
                loop {
                    let page = if whole {
                        whole_rendered_page(path, engine)
                    } else {
                        rendered_page(path, engine)
                    };
                    if let Some(page) = page {
                        return Some(page);
                    }
                    let refused = if whole {
                        whole_refused(path, engine)
                    } else {
                        refused(path, engine)
                    };
                    if refused || started.elapsed() > Duration::from_secs(90) {
                        return None;
                    }
                    std::thread::sleep(Duration::from_millis(100));
                }
            };

            for whole in [false, true] {
                let label = if whole { "whole" } else { "hover" };
                let started = std::time::Instant::now();
                match asked(whole, &started) {
                    Some(page) => {
                        let bytes = std::fs::read(&page).unwrap_or_default();
                        let text = String::from_utf8_lossy(&bytes);
                        let pages: Vec<&str> = text
                            .split("/Count ")
                            .skip(1)
                            .take(2)
                            .map(|rest| {
                                rest.split(|c: char| !c.is_ascii_digit())
                                    .next()
                                    .unwrap_or("")
                            })
                            .collect();
                        println!(
                            "{label}: {} ({} bytes) in {:?}, /Count {pages:?}",
                            page.display(),
                            bytes.len(),
                            started.elapsed()
                        );
                    }
                    None => println!("{label}: nothing — refused or timed out"),
                }
            }
        }
    }

    /// The two engines listed here (OnlyOffice, WordCraft — a subset of the four CLI engines)
    /// report `is_cli()`, non-empty `exe_name`/`engine_folder`, and distinct exe names.
    #[test]
    fn every_listed_engine_is_a_cli_engine_with_its_own_program() {
        let engines = [OfficeEngine::OnlyOffice, OfficeEngine::WordCraft];
        for engine in engines {
            assert!(engine.is_cli());
            assert!(!exe_name(engine).is_empty());
            assert!(!engine_folder(engine).is_empty());
        }

        assert_ne!(
            exe_name(engines[0]),
            exe_name(engines[1]),
            "each engine runs a program of its own"
        );
    }

    /// `program_in` returns an existing `wordcraft_path` over any detected install; a vanished
    /// `wordcraft_path` is never returned (falls back to `detected_program`, possibly `None`).
    #[test]
    fn a_pointed_at_program_wins_over_what_is_installed() {
        let folder = std::env::temp_dir().join("rust-hover-preview-cli-office-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let picked = folder.join("wordcraft-cli.exe");
        std::fs::write(&picked, b"a program this test never runs").expect("a written program");

        let config = AppConfig {
            wordcraft_path: picked.to_string_lossy().into_owned(),
            ..AppConfig::default()
        };
        assert_eq!(
            program_in(&config, OfficeEngine::WordCraft),
            Some(picked.clone()),
            "the pointed-at program is the one run"
        );

        let gone = folder.join("gone.exe");
        let config = AppConfig {
            wordcraft_path: gone.to_string_lossy().into_owned(),
            ..AppConfig::default()
        };
        assert_ne!(
            program_in(&config, OfficeEngine::WordCraft),
            Some(gone),
            "a path that has gone is not run"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// `hover_asks_whole_in` is true only for the ArtCraft trio with `pdf_full_mode` on (default)
    /// and a pin that starts full (`AppConfig::pinned_document_starts_full`); false for
    /// OnlyOffice/LibreOffice/MicrosoftOffice/ArtCraft. With `pdf_full_mode = false` it is false.
    /// PinOnly + `pin_enabled` starts pins as the page unless `solo_pin_mode = true`.
    #[test]
    fn a_hover_asks_for_the_whole_document_where_pins_start_in_full_mode() {
        let defaults = AppConfig::default();
        assert!(
            defaults.pdf_full_mode,
            "Full Mode is on where the app starts"
        );
        for engine in [
            OfficeEngine::WordCraft,
            OfficeEngine::GridCraft,
            OfficeEngine::DeckCraft,
        ] {
            assert!(
                hover_asks_whole_in(&defaults, engine),
                "{engine:?} ranges its hover and its pin starts whole"
            );
        }
        for engine in [
            OfficeEngine::OnlyOffice,
            OfficeEngine::LibreOffice,
            OfficeEngine::MicrosoftOffice,
            OfficeEngine::ArtCraft,
        ] {
            assert!(
                !hover_asks_whole_in(&defaults, engine),
                "{engine:?} has no ranged hover to combine"
            );
        }

        let page_only = AppConfig {
            pdf_full_mode: false,
            ..AppConfig::default()
        };
        for engine in [
            OfficeEngine::WordCraft,
            OfficeEngine::GridCraft,
            OfficeEngine::DeckCraft,
        ] {
            assert!(
                !hover_asks_whole_in(&page_only, engine),
                "{engine:?} keeps its hover on the ranged first page where Full Mode is off"
            );
        }

        // PinOnly without `solo_pin_mode` starts pins as the page; `solo_pin_mode = true` starts full.
        let solo = AppConfig {
            preview_mode: crate::config::config::PreviewMode::PinOnly,
            pin_enabled: true,
            solo_pin_mode: false,
            ..AppConfig::default()
        };
        assert!(!solo.pinned_document_starts_full());
        assert!(!hover_asks_whole_in(&solo, OfficeEngine::WordCraft));
        let solo_full = AppConfig {
            solo_pin_mode: true,
            ..solo
        };
        assert!(solo_full.pinned_document_starts_full());
        assert!(hover_asks_whole_in(&solo_full, OfficeEngine::WordCraft));
    }

    /// `hover_asks_whole_for` is false for Office families `office_condense::family_of` covers
    /// (`.pptx`/`.xlsx`/`.docx`) even when `hover_asks_whole_in` is true, and true for an
    /// uncovered format (`.odt`).
    #[test]
    fn a_condensable_office_document_keeps_its_hover_on_the_first_page() {
        let defaults = AppConfig::default();
        for (name, engine) in [
            ("talk.pptx", OfficeEngine::DeckCraft),
            ("book.xlsx", OfficeEngine::GridCraft),
            ("report.docx", OfficeEngine::WordCraft),
        ] {
            assert!(
                hover_asks_whole_in(&defaults, engine),
                "{name} would ask whole in Full Mode without condensing"
            );
            assert!(
                !hover_asks_whole_for(&defaults, Path::new(name), engine),
                "{name} is condensed for a hover, never asked whole"
            );
        }
        assert!(
            hover_asks_whole_for(&defaults, Path::new("paper.odt"), OfficeEngine::WordCraft),
            "a format the condense path does not cover keeps the one-conversion hover"
        );
    }

    /// `rendered_page` falls back to the `-full` artifact when the ranged key is empty and
    /// prefers the ranged page when both are kept; `whole_rendered_page` returns the `-full`
    /// artifact.
    #[test]
    fn the_whole_artifact_stands_in_for_the_hover_page() {
        let folder = std::env::temp_dir().join("rust-hover-preview-cli-office-whole-hover-page");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let source = folder.join("report.docx");
        std::fs::write(&source, b"a document").expect("a written document");

        let engine = OfficeEngine::WordCraft;
        let whole_name = artifact_engine(engine, true);
        document_cache::forget(&source, engine.as_str());
        document_cache::forget(&source, &whole_name);

        let whole = document_cache::store(
            &source,
            &whole_name,
            PageKind::Pdf,
            b"%PDF-1.7 the whole document",
        )
        .expect("a kept whole document");
        assert_eq!(
            rendered_page(&source, engine),
            Some(whole.path.clone()),
            "the hover's page is the first page of the whole PDF"
        );
        assert_eq!(
            whole_rendered_page(&source, engine),
            Some(whole.path.clone()),
            "and the pin opens the same artifact"
        );

        let first = document_cache::store(
            &source,
            engine.as_str(),
            PageKind::Pdf,
            b"%PDF-1.7 the first page",
        )
        .expect("a kept first page");
        assert_eq!(
            rendered_page(&source, engine),
            Some(first.path.clone()),
            "the engine's own ranged page is preferred where both are kept"
        );
        assert_eq!(
            whole_rendered_page(&source, engine),
            Some(whole.path.clone()),
            "while the whole document stays the pin's"
        );

        document_cache::forget(&source, engine.as_str());
        document_cache::forget(&source, &whole_name);
        let _ = std::fs::remove_file(&source);
    }

    /// `refused_in` with Full Mode on requires both the `-full` key and the engine's own key to
    /// be refused for a non-condensable `.odt`; a stored first page makes it `false` regardless.
    /// With Full Mode off, and for a condensable `.docx` (which never asks whole), the engine's
    /// own refusal alone decides.
    #[test]
    fn a_whole_refusal_alone_does_not_turn_the_hover_down() {
        let folder = std::env::temp_dir().join("rust-hover-preview-cli-office-whole-refusal");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let engine = OfficeEngine::WordCraft;
        let whole_name = artifact_engine(engine, true);
        let full_on = AppConfig::default();
        let full_off = AppConfig {
            pdf_full_mode: false,
            ..AppConfig::default()
        };
        let clear = |source: &Path| {
            for name in [engine.as_str(), whole_name.as_str()] {
                document_cache::store(source, name, PageKind::Pdf, b"%PDF-1.7 clear")
                    .expect("a kept clearing page");
                document_cache::forget(source, name);
            }
        };

        let refused_both = folder.join("refused-both.odt");
        std::fs::write(&refused_both, b"a document").expect("a written document");
        clear(&refused_both);
        assert!(!refused_in(&full_on, &refused_both, engine));
        document_cache::refuse(&refused_both, &whole_name);
        assert!(
            !refused_in(&full_on, &refused_both, engine),
            "a whole refused alone leaves the first-page fallback still to try"
        );
        document_cache::refuse(&refused_both, engine.as_str());
        assert!(
            refused_in(&full_on, &refused_both, engine),
            "both turned down is the hover turned down"
        );
        document_cache::store(
            &refused_both,
            engine.as_str(),
            PageKind::Pdf,
            b"%PDF-1.7 a kept first page",
        )
        .expect("a kept first page");
        assert!(
            !refused_in(&full_on, &refused_both, engine),
            "a first page in hand answers the hover whatever the whole conversion said"
        );
        clear(&refused_both);
        let _ = std::fs::remove_file(&refused_both);

        let refused_whole_only = folder.join("refused-whole-only.odt");
        std::fs::write(&refused_whole_only, b"a document").expect("a written document");
        clear(&refused_whole_only);
        document_cache::refuse(&refused_whole_only, &whole_name);
        assert!(
            !refused_in(&full_off, &refused_whole_only, engine),
            "with Full Mode off, a whole refusal is not the hover's question"
        );
        document_cache::refuse(&refused_whole_only, engine.as_str());
        assert!(
            refused_in(&full_off, &refused_whole_only, engine),
            "the hover's own ranged conversion turned down is the hover turned down"
        );
        clear(&refused_whole_only);
        let _ = std::fs::remove_file(&refused_whole_only);

        let condensable = folder.join("condensable.docx");
        std::fs::write(&condensable, b"a document").expect("a written document");
        clear(&condensable);
        document_cache::refuse(&condensable, &whole_name);
        assert!(
            !refused_in(&full_on, &condensable, engine),
            "a condensed Office hover never asks whole, so a whole refusal is not its answer"
        );
        document_cache::refuse(&condensable, engine.as_str());
        assert!(
            refused_in(&full_on, &condensable, engine),
            "its ranged first page turned down is the hover turned down"
        );
        clear(&condensable);
        let _ = std::fs::remove_file(&condensable);
    }
}
