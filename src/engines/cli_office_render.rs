//! Office documents rendered by a command-line converter.
//!
//! ONLYOFFICE's Document Builder and the three ArtCraft CLIs (WordCraft, GridCraft and
//! DeckCraft, one per Office family) are converters rather than applications: each reads a
//! document, writes a page and exits. What they have in common is the whole of the work here, so they share one implementation and differ
//! only in the program asked and the arguments it is given.
//!
//! Nothing is bundled with this app and nothing is linked against: the engine is the user's own
//! installation, looked for where it installs, and run as the user runs it. A conversion is a
//! launch, so a page is converted once per document and kept as a page, named for the document,
//! the version of it and this engine (see `document_cache`). One conversion runs at a time,
//! because one converter at a time is what a hover needs.
//!
//! The program is the first one found: a path the user pointed at in the tray, then the
//! installation folders below, then the `PATH`. A pointed-at path that has gone is not fatal:
//! what is installed is used instead, and the tray re-marks it.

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

/// How often the give-up wait looks.
const CONVERSION_POLL: Duration = Duration::from_millis(100);

/// The thread conversions run on, and the one document waiting behind whatever is being drawn
/// now. One for both engines: a hover is one document, and a conversion is a launch either way.
static WORKER: Lazy<Worker> = Lazy::new(|| Worker::new(None));

/// The one conversion running at a time, for the reason the worker is one.
static CONVERTING: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));

/// Clear a stage tree a previous run's conversion left behind, unless this run is converting
/// right now. Called once, from the tray's startup sweep (`document_cache::discard_leftovers`).
pub(crate) fn discard_a_leftover_stage() {
    if CONVERTING.try_lock().is_err() {
        return;
    }

    let Some(folder) = workspace() else {
        return;
    };

    let _ = std::fs::remove_dir_all(folder.join("stage"));
}

/// The program an engine runs, by the name a record carries and the file a folder is searched
/// for.
fn exe_name(engine: OfficeEngine) -> &'static str {
    match engine {
        OfficeEngine::OnlyOffice => "docbuilder.exe",
        OfficeEngine::WordCraft => "wordcraft-cli.exe",
        OfficeEngine::GridCraft => "gridcraft-cli.exe",
        OfficeEngine::DeckCraft => "deckcraft-cli.exe",
        _ => "",
    }
}

/// The folder a portable copy may be put in, beside `config.ini`, the way LibreOffice's is.
fn engine_folder(engine: OfficeEngine) -> &'static str {
    match engine {
        OfficeEngine::OnlyOffice => "onlyoffice",
        OfficeEngine::WordCraft => "wordcraft",
        OfficeEngine::GridCraft => "gridcraft",
        OfficeEngine::DeckCraft => "deckcraft",
        _ => "",
    }
}

/// The path the user pointed at, where one is set. Trimmed the way `config.ini` is read.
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

/// The folders a program of this engine's may be in, in the order they are tried.
///
/// ONLYOFFICE's Document Builder is an SDK archive rather than an installer, so what is listed
/// here is where one is sensibly unpacked; WordCraft's MSI installs into `%LOCALAPPDATA%` by
/// default and into `Program Files` when it is installed for every user.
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
            // The ArtCraft installers put each app in a folder of its own name under
            // `ArtCraft`, per-user by default and for every user where so installed.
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

/// The `Program Files` folders this machine has: the 64-bit one, the 32-bit one and the
/// architecture-neutral name, each where the environment names it.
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

/// The first program of that name on the `PATH`, where the engine was put there rather than
/// installed.
fn on_path(name: &str) -> Option<PathBuf> {
    let path = std::env::var_os("PATH")?;

    std::env::split_paths(&path)
        .map(|folder| folder.join(name))
        .find(|candidate| candidate.is_file())
}

/// The program this engine runs under `config`: the pointed-at path where it is still there,
/// the first installation otherwise, and nothing at all where neither is.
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

/// The program the machine's own folders and `PATH` answer with, whatever the user has pointed
/// at: what the tray's detection row shows, and what is run when no pointed-at path is there.
pub fn detected_program(engine: OfficeEngine) -> Option<PathBuf> {
    if !engine.is_cli() {
        return None;
    }

    candidates(engine)
        .into_iter()
        .find(|candidate| candidate.is_file())
        .or_else(|| on_path(exe_name(engine)))
}

/// The program this engine runs here and now, read from the configuration. It is the same
/// answer as [`program_in`], for a caller with no configuration in hand.
pub fn program(engine: OfficeEngine) -> Option<PathBuf> {
    CONFIG
        .lock()
        .ok()
        .and_then(|config| program_in(&config, engine))
}

/// Whether there is a program to draw this engine's documents with, under `config`.
pub fn available_in(config: &AppConfig, engine: OfficeEngine) -> bool {
    program_in(config, engine).is_some()
}

/// Whether there is a program to draw this engine's documents with, here and now.
pub fn available(engine: OfficeEngine) -> bool {
    program(engine).is_some()
}

/// Whether this engine's hover is a ranged first page rather than the whole document, with
/// the whole document kept apart under the `-full` name for a pin (see `document_cache`).
///
/// DeckCraft exports one slide, GridCraft the first sheet and WordCraft the first page;
/// ONLYOFFICE's Document Builder has no page or sheet selection to ask for, so its one
/// conversion is both, under its own name.
fn ranges_hover(engine: OfficeEngine) -> bool {
    engine.ranges_hover()
}

/// The name an artifact of `engine` is kept under: the whole document's where the hover is
/// ranged and this artifact is the whole one, the engine's own everywhere else.
fn artifact_engine(engine: OfficeEngine, whole: bool) -> String {
    if whole && ranges_hover(engine) {
        document_cache::whole_engine(engine.as_str())
    } else {
        engine.as_str().to_owned()
    }
}

/// Whether a hover of `engine` asks for the whole document in one conversion instead of the
/// ranged first page: the ArtCraft trio, where a pin of this document would start in Full Mode
/// (see `AppConfig::pinned_document_starts_full`). The one conversion then answers both — the
/// hover draws its first page from the whole PDF, and the pin opens the same artifact without
/// a second launch — where a Full Mode pin of a page-only hover would otherwise commission
/// another conversion of a document the engine lays out in full either way.
///
/// An Office document whose family `office_condense` handles never takes that road: its hover
/// is the condensed first page, and a Full Mode pin commissions the whole document on take-up
/// if it needs one. Asking for the whole document here would bypass condensing and make the
/// hover pay for every slide, sheet or page again.
///
/// ONLYOFFICE's one conversion is its whole document already, and Microsoft Office exports one
/// page by design: neither is ranged, so neither has a choice to make here.
fn hover_asks_whole_in(config: &AppConfig, engine: OfficeEngine) -> bool {
    engine.is_cli() && ranges_hover(engine) && config.pinned_document_starts_full()
}

/// Whether a hover of `path` and `engine` asks for the whole document in one conversion: the
/// Full Mode one-conversion road (see [`hover_asks_whole_in`]) for the formats condensing does
/// not cover, never for an Office family it does.
fn hover_asks_whole_for(config: &AppConfig, path: &Path, engine: OfficeEngine) -> bool {
    hover_asks_whole_in(config, engine)
        && crate::engines::office_condense::family_of(path).is_none()
}

/// [`hover_asks_whole_for`] against the configuration in force.
fn hover_asks_whole(path: &Path, engine: OfficeEngine) -> bool {
    CONFIG
        .lock()
        .map(|config| hover_asks_whole_for(&config, path, engine))
        .unwrap_or(false)
}

/// The page already drawn for this version of the document by this engine, if there is one:
/// the hover's page — the first page, slide or sheet where the engine ranges its hover.
///
/// A ranged engine's whole artifact is a page too: the first page of the whole PDF is the
/// hover's page, so where the hover asked for the whole document (see
/// `hover_asks_whole_in`) and the engine's own ranged name holds nothing, the whole document
/// stands in for it.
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

/// The whole document this engine has already converted for this version of it, if there is
/// one: the artifact a pin opens in the PDF viewer. Where the hover is not ranged it is the
/// hover's own page, which is the whole document already.
pub fn whole_rendered_page(path: &Path, engine: OfficeEngine) -> Option<PathBuf> {
    if !ranges_hover(engine) {
        return rendered_page(path, engine);
    }

    let page = document_cache::page(path, &artifact_engine(engine, true))?;

    usable(&page).then_some(page.path)
}

/// Whether this engine has already turned this version of the document down, under `config`:
/// a hover page is not in hand and neither conversion that would answer it is coming.
///
/// A hover that asks for the whole document (see `hover_asks_whole_in`) is only turned down
/// once the whole conversion has been refused and the first-page fallback beside it as well
/// (see `rendered_whole_for_hover`): a whole refused alone leaves the first page still to try,
/// and one refused after the first page succeeded is answered by that page.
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

/// Whether this engine has already turned this version of the document down.
pub fn refused(path: &Path, engine: OfficeEngine) -> bool {
    match CONFIG.lock() {
        Ok(config) => refused_in(&config, path, engine),
        Err(_) => document_cache::refused(path, engine.as_str()),
    }
}

/// Whether this engine has turned down the whole document for this version of it: a pin
/// waiting on that conversion reads it as the whole conversion not coming, and keeps the
/// hover's page it already has (see `pdf_viewer::whole_pdf_is_owed`).
pub fn whole_refused(path: &Path, engine: OfficeEngine) -> bool {
    if !ranges_hover(engine) {
        return refused(path, engine);
    }

    document_cache::refused(path, &artifact_engine(engine, true))
}

/// Ask the engine for a page for `path`.
///
/// Where a pin would start in Full Mode and the engine ranges its hover (see
/// `hover_asks_whole_for`), the hover asks for the whole document in one conversion — its
/// page is the first page of that PDF, and the pin then opens the same kept artifact instead
/// of commissioning a second conversion. Otherwise the hover asks for its ranged first page
/// on its own, as it always did, condensed where this app can make one.
///
/// Nothing is waited on: the conversion runs on the worker above, and what a caller watches
/// for is the page appearing in the folder it is kept in, or the mark that says it is not
/// coming.
pub fn request(path: &Path, engine: OfficeEngine) {
    if hover_asks_whole(path, engine) {
        request_whole_for_hover(path, engine);
    } else {
        request_artifact(path, engine, false);
    }
}

/// Ask for the whole document on a hover's behalf, where one conversion is to serve both the
/// hover's page and the pin's whole document (see `hover_asks_whole_in`).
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

/// Ask the engine for the whole document for `path`, for a pin that will open it in the PDF
/// viewer: the same ask with the whole artifact named, which is the hover's own conversion
/// where the engine does not range its hover.
pub fn request_whole(path: &Path, engine: OfficeEngine) {
    request_artifact(path, engine, true);
}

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

/// The one-conversion hover of a ranged engine whose pins start in Full Mode: the whole
/// document is converted first and kept under its `-full` name — which is the hover's page as
/// much as the pin's document — and where that conversion is turned down the ranged first
/// page is asked for instead, under the engine's own name.
///
/// A whole conversion refused while the first page still works is answered by that first
/// page: the whole conversion is a way to answer both in one launch, never a reason to show
/// nothing where a page could be drawn. A pin of such a document reads the whole refusal and
/// keeps the first page standing (see `pdf_viewer::whole_pdf_is_owed`).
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

/// Convert a document whose page is not kept yet, and keep what the engine drew.
///
/// `whole` names which artifact is drawn: the hover's ranged first page, or the whole
/// document a pin opens. The two are kept apart (see `artifact_engine`), and a refusal is
/// marked under the artifact it was refused for, so a whole document a pin could not have
/// does not refuse the hover its first page.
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

/// Whether a kept page is there and is a PDF.
fn usable(page: &Page) -> bool {
    let Ok(mut file) = std::fs::File::open(&page.path) else {
        return false;
    };
    let mut header = [0u8; 5];
    std::io::Read::read_exact(&mut file, &mut header).is_ok() && &header == b"%PDF-"
}

/// The folder the converters work in, under this app's own data folder.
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

/// Convert `source` into a page, by running the engine the way a user would and reading what
/// it wrote.
///
/// A hover (`whole` off) asks the ArtCraft CLIs for the first page only, where the engine
/// can be asked for one — a deck's first slide, a workbook's first sheet, a document's first
/// page — because a hover shows one page and a whole conversion lays out every page and
/// sheet before it. A pin asks for the whole document, which is kept apart under the
/// `-full` name (see `artifact_engine`).
fn convert(program: &Path, source: &Path, engine: OfficeEngine, whole: bool) -> Option<Page> {
    let folder = workspace()?;
    let stage = folder.join("stage").join(engine.as_str());
    std::fs::remove_dir_all(&stage).ok();
    std::fs::create_dir_all(&stage).ok()?;
    let _stage_guard = supervisor::TempDirGuard::new(stage.clone());

    // Only a ranged hover asks for a page rather than the whole document. ONLYOFFICE's one
    // conversion is both the hover's page and the pin's whole document, so condensing its
    // input would condense what a Full Mode pin later opens; the ArtCraft trio ranges its
    // hover and is condensed here, while a whole conversion always uses the original.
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

    // A condensed copy the converter would not draw is this attempt's failure, not the
    // document's: ask for the original in its place before anything is refused.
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

/// One run of the converter for `input`, returning the PDF it wrote. The cache key and
/// refusal remain the original `source`'s wherever the caller stores the result.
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
            // The SDK finds its own resources from the folder it was started in, so the
            // converter runs where it is installed rather than where the app happens to be.
            // The Document Builder has no page selection to ask for: its one conversion is
            // the whole document whole, hover and pin alike.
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

/// The arguments an ArtCraft CLI is run with to write `output` for `source`: the whole
/// document where `whole`, the first page only where not — each engine asked the way its own
/// command surface answers (see `convert`).
///
/// A path inside a command is a JSON string, escaped the way the Document Builder script's
/// paths are (`js_string`).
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
            // The first sheet, not the active one: sheet 0 is activated in the same run, so
            // the export that follows writes the first sheet's pages and no other sheet is
            // laid out — the hover every other engine gives a workbook (its first sheet).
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
            // `file.exportPdf` takes no page selection — every parameter it might be given is
            // silently ignored — but `file.printPdf` prints the pages it is asked for: page 1
            // only, which is the whole of a hover.
            format!(
                "file.printPdf={{\"path\":{},\"pages\":\"1\"}}",
                js_string(output)
            ),
        ],
        OfficeEngine::GridCraft => vec![
            // `gridcraft-cli convert` writes the active sheet only, so the workbook is
            // exported whole through its command surface instead: every sheet, honoring
            // each sheet's Page Setup (verified against a two-sheet workbook).
            "run".to_owned(),
            "--in".to_owned(),
            source.to_string_lossy().into_owned(),
            "--cmd".to_owned(),
            format!(
                "file.exportPdf={{\"path\":{},\"sheets\":\"all\"}}",
                js_string(output)
            ),
        ],
        // WordCraft and DeckCraft convert a whole document to the format the output
        // extension names, PDF included: a deck's slides, a word document's pages.
        _ => vec![
            "convert".to_owned(),
            source.to_string_lossy().into_owned(),
            output.to_string_lossy().into_owned(),
        ],
    }
}

/// The Document Builder script that opens `source` and saves it as a PDF at `output`.
///
/// Paths are JavaScript string literals: a Windows path's backslashes are escapes there, so
/// each one is written twice, and a quote in a file name is escaped as well.
fn onlyoffice_script(source: &Path, output: &Path) -> String {
    format!(
        "builderJS.OpenFile({});\nbuilderJS.SaveFile(\"pdf\", {});\nbuilderJS.CloseFile();\n",
        js_string(source),
        js_string(output)
    )
}

/// One path as a JavaScript string literal.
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

    /// A Windows path is a JavaScript string with escapes in it, and a script with a path that
    /// is not escaped is a script that opens the wrong file or no file at all.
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

    /// The script names the file it opens and the page it writes, and nothing else.
    #[test]
    fn asks_the_document_builder_for_a_pdf_of_the_document() {
        let script = onlyoffice_script(
            Path::new(r"C:\docs\report.docx"),
            Path::new(r"C:\stage\page.pdf"),
        );

        assert!(script.contains(r#"builderJS.OpenFile("C:\\docs\\report.docx");"#));
        assert!(script.contains(r#"builderJS.SaveFile("pdf", "C:\\stage\\page.pdf");"#));
    }

    /// A hover asks each ArtCraft CLI for its first page only, and a pin for the whole
    /// document: the deck's first slide, the workbook's first sheet activated in the same
    /// run (not the active one it was saved showing), and the document's first page through
    /// the print road, whose page selection is the one that answers.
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

    /// The ArtCraft trio ranges its hover and keeps the whole apart under the `-full` name;
    /// ONLYOFFICE has no page selection to ask for, so its one conversion is both artifacts
    /// under its own name.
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

    /// The hover and whole conversions through the worker, against the installed CLIs:
    /// `RHP_CLI_PROBE="deckcraft=C:\\docs\\talk.pptx;gridcraft=C:\\docs\\book.xlsx;wordcraft=C:\\docs\\report.docx"`
    /// then `cargo test -- --ignored --nocapture cli_conversion_probe`. Each engine named is
    /// asked first for its hover page and then for the whole document, and what came back is
    /// printed with its page count, which is the whole of what the split keys promise: the
    /// hover's artifact is one page, the whole's is the document.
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

    /// Every engine this module draws for is a CLI engine with a program of its own.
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

    /// A program the user pointed at is the one run, whatever is installed; a path that has
    /// gone is not run, and what is installed answers instead.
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

    /// The ArtCraft trio asks for the whole document on a hover where a pin of it would start
    /// in Full Mode — one conversion serving the hover's page and the pin's document — and for
    /// the ranged first page wherever Full Mode is off or the pin starts as the page (a solo
    /// pin mode without its own Full Mode row). ONLYOFFICE's conversion is already whole, and
    /// Microsoft Office's one page is never in this module's hands.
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

        // A solo pin mode starts its pins as the page unless its own Full Mode row is on.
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

    /// An Office family the condense path covers keeps its hover on the ranged first page
    /// even where a pin starts in Full Mode: condensing only makes the hover faster, and the
    /// whole document is the pin's own conversion on take-up. A format no condense reader
    /// covers keeps the one-conversion Full Mode hover.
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

    /// The whole artifact a one-conversion hover keeps under the `-full` name is the hover's
    /// page too: `rendered_page` answers with it where the engine's own ranged name holds
    /// nothing, and prefers the ranged page where both are kept, while the pin's
    /// `whole_rendered_page` always answers the whole document.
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

    /// A hover that asked for the whole document is only refused once both the whole
    /// conversion and the first-page fallback beside it have been turned down: a whole
    /// refused alone leaves the first page to try, and a page still standing answers the
    /// hover however the whole conversion went. With Full Mode off the first-page refusal is
    /// the hover's answer on its own.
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
