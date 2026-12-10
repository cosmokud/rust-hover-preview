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

use crate::config::config::{AppConfig, OfficeEngine};
use crate::engines::document_cache::{self, Page, PageKind};
use crate::engines::supervisor::{self, Worker};
use crate::CONFIG;
use directories::BaseDirs;
use once_cell::sync::Lazy;
use std::path::{Path, PathBuf};
use std::process::Stdio;
use std::sync::Mutex;
use std::time::Duration;

/// How long a conversion is given. ONLYOFFICE's Document Builder starts its whole conversion
/// core for a page, and a large document is the slow one; a document neither engine can read
/// does not finish at all, which is what the bound is for.
const CONVERSION_GIVE_UP: Duration = Duration::from_secs(60);
/// How often the wait above looks.
const CONVERSION_POLL: Duration = Duration::from_millis(100);

/// The thread conversions run on, and the one document waiting behind whatever is being drawn
/// now. One for both engines: a hover is one document, and a conversion is a launch either way.
static WORKER: Lazy<Worker> = Lazy::new(|| Worker::new(None));

/// The one conversion running at a time, for the reason the worker is one.
static CONVERTING: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));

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

/// The page already drawn for this version of the document by this engine, if there is one.
pub fn rendered_page(path: &Path, engine: OfficeEngine) -> Option<PathBuf> {
    let page = document_cache::page(path, engine.as_str())?;

    usable(&page).then_some(page.path)
}

/// Whether this engine has already turned this version of the document down.
pub fn refused(path: &Path, engine: OfficeEngine) -> bool {
    document_cache::refused(path, engine.as_str())
}

/// Ask the engine for a page for `path`.
///
/// Nothing is waited on: the conversion runs on the worker above, and what a caller watches
/// for is the page appearing in the folder it is kept in, or the mark that says it is not
/// coming.
pub fn request(path: &Path, engine: OfficeEngine) {
    if !engine.is_cli() || !available(engine) {
        return;
    }
    if rendered_page(path, engine).is_some() || refused(path, engine) {
        return;
    }

    let document = path.to_path_buf();
    WORKER.request(move || {
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            rendered(&document, engine);
        }));
    });
}

/// Convert a document whose page is not kept yet, and keep what the engine drew.
fn rendered(path: &Path, engine: OfficeEngine) -> Option<PathBuf> {
    let program = program(engine)?;
    if let Some(page) = rendered_page(path, engine) {
        return Some(page);
    }
    if refused(path, engine) {
        return None;
    }

    let _seat = CONVERTING.lock().ok()?;
    if let Some(page) = rendered_page(path, engine) {
        return Some(page);
    }
    if refused(path, engine) {
        return None;
    }

    let Some(page) = convert(&program, path, engine) else {
        document_cache::refuse(path, engine.as_str());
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
fn convert(program: &Path, source: &Path, engine: OfficeEngine) -> Option<Page> {
    let folder = workspace()?;
    let stage = folder.join("stage").join(engine.as_str());
    std::fs::remove_dir_all(&stage).ok();
    std::fs::create_dir_all(&stage).ok()?;

    let output = stage.join("page.pdf");

    let mut command = supervisor::hidden_command(program);
    match engine {
        OfficeEngine::OnlyOffice => {
            // The SDK finds its own resources from the folder it was started in, so the
            // converter runs where it is installed rather than where the app happens to be.
            if let Some(folder) = program.parent() {
                command.current_dir(folder);
            }
            let script = stage.join("convert.js");
            std::fs::write(&script, onlyoffice_script(source, &output)).ok()?;
            command.arg(&script);
        }
        OfficeEngine::WordCraft | OfficeEngine::DeckCraft => {
            // Both CLIs convert a whole document to the format the output extension names,
            // PDF included: a deck's slides, a word document's pages.
            command.arg("convert").arg(source).arg(&output);
        }
        OfficeEngine::GridCraft => {
            // `gridcraft-cli convert` writes the active sheet only, so the workbook is
            // exported whole through its command surface instead: every sheet, honoring
            // each sheet's Page Setup (verified against a two-sheet workbook). The path
            // is a JSON string, escaped the way the Document Builder script's paths are.
            let export = format!(
                "file.exportPdf={{\"path\":{},\"sheets\":\"all\"}}",
                js_string(&output)
            );
            command
                .arg("run")
                .arg("--in")
                .arg(source)
                .arg("--cmd")
                .arg(export);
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

    let drawn = supervisor::wait(&mut child, CONVERSION_GIVE_UP, CONVERSION_POLL).is_some();

    crate::app::engine_processes::forget(child.id());

    if !drawn {
        return None;
    }

    let page =
        supervisor::read_file_within_budget(&output, crate::config::config::decode_budget_bytes())?;
    if !page.starts_with(b"%PDF-") {
        return None;
    }

    document_cache::store(source, engine.as_str(), PageKind::Pdf, &page)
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
}
