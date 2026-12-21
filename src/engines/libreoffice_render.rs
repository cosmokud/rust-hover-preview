//! Design documents rendered by an installed LibreOffice.
//!
//! A CorelDRAW document is a vector drawing, and what this app reads of one by itself is
//! the picture the application saved for a file manager — small, and soft when the
//! preview is enlarged. The drawing itself is in a proprietary object format three
//! generations deep, which is why this app has no reader for it. LibreOffice has one: its
//! import filters ship the Document Liberation Project's libraries, `libcdr` among them,
//! and those parse the drawing rather than its thumbnail. So where LibreOffice is
//! installed it is asked first, and what it hands back is a PDF — a page of vector data,
//! which the PDF path already draws at whatever size a preview is shown at. Where it is
//! not installed, nothing changes: the readers of the pictures the files carry are the
//! fallback, and they are also what answers a document the engine cannot read.
//!
//! Nothing is bundled with this app and nothing is linked against: the engine is the
//! user's own installation, looked for where it installs — and beside `config.ini` for a
//! portable copy — and run as the user runs it. What that costs is a launch, which is
//! seconds, so a conversion happens once per document: the PDF it wrote is kept as a page,
//! named for the document, the version of it that was converted and this engine, and every
//! hover after the first is a read of that file (see `document_cache`). One conversion runs at
//! a time, because one LibreOffice at a time is what its own profile allows.
//!
//! The engine is asked about the names its filters read and no others — the formats of
//! the libraries above, CorelDRAW's and the rest — so a Photoshop document, a Krita
//! project or a Procreate file never pays for a launch that could not answer.
//!
//! One document of another kind is asked about as well, and it is the one case the list is
//! not consulted about: an Office document whose own application is not installed. There is
//! no Word, Excel or PowerPoint on the machine to draw a page for one, and this engine's
//! filters read the format, so the page is this engine's and the hover shows it as the
//! Office document the file is, at that kind's own scale (see `libre_formats`). Which files
//! those are is answered in one place, `libre_formats::engine_page_kind`, and it is asked by
//! the caller and by [`request`] alike: a page asked for by one side and refused by the
//! other would be a hover waiting for a conversion nothing was ever asked to make.
//!
//! A conversion is seconds, and it is not one a preview can wait on: the caller is the
//! preview loop, and a loop held inside a launch is a hover that does not come up, a tray
//! that does not answer and a pointer that cannot leave the file it is on. So the engine
//! runs on a thread of its own. What the loop asks is [`request`], which returns at once,
//! and what it waits on is the page appearing under [`rendered_page`] — the same wait an
//! Office document has, in the same box, with the hover replayed when the page lands.
//! Nothing on the drawing side converts a document either: the loader asks for a page that
//! is there and reads it, and a page that is not there yet is the wait above. The engine
//! draws one document at a time, because one profile is one seat, and the document waiting
//! behind it is the newest one asked for.
//!
//! An engine that has stopped answering is the other half of that. The filters of a
//! document the engine cannot really read do not always fail: they can spin — measured on
//! a Flash file, one core at a hundred percent, no page, past every bound — and a
//! conversion like that holds the seat, burns a core and would cost every document after
//! it. A conversion that has run longer than any conversion takes is therefore ended by
//! name and id, from both sides of it: the engine thread gives up on the process it is
//! waiting on, and a document asked for in the meantime ends that same process rather than
//! queueing behind it. The document it was on is remembered as one the engine will not
//! draw, so the launch is paid for once and never again, and the preview that asked for it
//! is answered rather than left spinning. What is ended is the engine itself rather than
//! the process that asked it for a page: a conversion handed to an engine that is being
//! kept runs *inside* it (see below), so a run that has stopped answering is ended by
//! letting the engine go, which is also what tells the next document it has a fresh one.
//!
//! What a launch costs is an application start — filter chains, fonts, the libraries above
//! — and it is paid again for every document, which is what the idle setting is about. An
//! engine started for one document can be kept for the next: started headless with a
//! document of this app's own held open, it is a running instance, and a `--convert-to`
//! issued beside it is handed to *that* instance rather than starting a second one — the
//! page it writes lands in the folder this side reads, and the process that was spawned to
//! ask for it does no work at all and exits. Measured on one document, 1.2 s cold against
//! 0.6 s handed to a kept engine; the work itself is the same either way, and what is
//! saved is the start. The document it holds is a stub of this app's own — a one-paragraph
//! flat OpenDocument text file written beside the profile — because an instance holding
//! nothing is not a running instance at all: started with `--accept` (a UNO socket) or
//! with `--invisible` and no document, it either takes no work or is evicted by the next
//! launch, and both were measured. Holding one costs what any LibreOffice costs to keep
//! open — a few hundred megabytes — which is what the setting is for: `Office Engine TTL`
//! names how long past its last conversion the engine is kept, and `0 seconds` is the
//! setting switched off, which is an engine per document, exactly as it was.
//!
//! The engine is started only by the conversion that needs a page: nothing is launched ahead of
//! a document, so a hover that is answered from the page cache or asks about a kind the engine
//! does not draw costs no engine start.

use crate::config::config::{engine_give_up, AppConfig, EngineIdle, OfficeEngine};
use crate::engines::document_cache::{self, Page, PageKind};
use crate::engines::supervisor::{self, Adapter, Worker};
use crate::CONFIG;
use directories::BaseDirs;
use once_cell::sync::Lazy;
use std::path::{Path, PathBuf};
use std::process::Stdio;
use std::sync::Mutex;
use std::time::{Duration, Instant};

/// How often the give-up wait looks.
const CONVERSION_POLL: Duration = Duration::from_millis(100);

/// How long the engine thread waits between two looks while a kept engine is alive and its
/// setting can expire: the TTL and the away timer are read live, so a kept engine's clocks are
/// looked at this often rather than only when a document arrives.
const KEPT_IDLE_TICK: Duration = Duration::from_secs(1);

/// The engine's own program, by the name a record carries: what a conversion that is given
/// up on is ended by, and what the next run's reaper looks for.
const ENGINE_IMAGE: &str = "soffice.exe";
/// The engine behind it: the application itself runs as a child of that small launcher, and
/// it is the half that holds a document open (see `let_go` and `engine_child`).
const ENGINE_BIN_IMAGE: &str = "soffice.bin";

/// The document the kept engine holds: the name it is written under, beside the profile, and
/// the document itself — one paragraph of flat OpenDocument text, which is everything an
/// instance needs to be a running one. What it says does not matter and nothing reads it;
/// what matters is that the engine has a document open, which is what makes a launch beside
/// it hand the work over rather than start a second engine (see the module docs).
const HOLDER_NAME: &str = "holder.fodt";
const HOLDER_DOCUMENT: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8"?>"#,
    r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
    r#"office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">"#,
    r#"<office:body><office:text><text:p>rust-hover-preview</text:p></office:text></office:body>"#,
    r#"</office:document>"#,
);

/// How long a request waits for a kept engine to have its document open.
///
/// A request made before it does starts a second engine beside the first — measured, and the
/// one thing keeping an engine is not for — so the wait is what a conversion owes the engine
/// that is starting; what it costs is bounded by the engine start it replaces. An engine
/// whose process is gone is not waited for at all, so a broken installation costs this once
/// and never again.
const READY_WAIT: Duration = Duration::from_secs(3);
/// How often the wait above looks.
const READY_POLL: Duration = Duration::from_millis(50);

/// Where LibreOffice keeps its program, for the two places it installs and for a portable
/// copy a user may have put beside `config.ini`: the detected program, before anything is
/// pointed at (see [`program_in`]).
///
/// Asked fresh every time, where an installation cache would do: three `is_file` checks are
/// nothing beside a hover, and a cache would go on naming a program for the rest of the run
/// after the machine lost it — the setting being put right at a reload, and the tray row
/// being greyed, both ask whether the engine is here *now*. The command-line engines ask
/// their folders fresh the same way (`cli_office_render::candidates`).
fn soffice() -> Option<PathBuf> {
    for candidate in [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ] {
        let path = Path::new(candidate);
        if path.is_file() {
            return Some(path.to_path_buf());
        }
    }

    let portable = AppConfig::config_path()?
        .parent()?
        .join("libreoffice")
        .join("program")
        .join("soffice.exe");

    portable.is_file().then_some(portable)
}

/// The folder the engine works in: the profile it runs under, the stub document a kept instance
/// holds open, and the folder a conversion is staged in.
///
/// It is this app's own folder under `%LOCALAPPDATA%`, where the other engine state lives —
/// the profiles a run of the browser is kept in, and the records of the processes an earlier run
/// started — rather than beside the pages: none of what is here is a page, and where pages are
/// kept is the cache's own business (see `document_cache`). Nothing of the user's stays in it
/// longer than a conversion takes: the stage folder is emptied before every conversion, and the
/// document a kept engine holds is a stub of this app's own.
fn workspace() -> Option<PathBuf> {
    if let Some(portable) = crate::paths::data_root() {
        return Some(portable.join("libreoffice"));
    }
    Some(
        BaseDirs::new()?
            .data_local_dir()
            .join("rust-hover-preview")
            .join("libreoffice"),
    )
}

/// The program this engine runs under `config`: the pointed-at path where it is still
/// there, the detected installation otherwise, and nothing at all where neither is.
///
/// The pointed-at path is what an installation outside the folders above is asked through:
/// a `soffice.exe` in a folder of its own, from an install that put it somewhere else, or
/// from a portable copy that is not beside `config.ini`.
pub fn program_in(config: &AppConfig) -> Option<PathBuf> {
    let pointed = config.libreoffice_path.trim();
    if !pointed.is_empty() {
        let path = PathBuf::from(pointed);
        if path.is_file() {
            return Some(path);
        }
    }

    detected_program()
}

/// The program the machine's own folders answer with, whatever the user has pointed at:
/// what the tray's detection row shows, and what is run when no pointed-at path is there.
pub fn detected_program() -> Option<PathBuf> {
    soffice()
}

/// The program this engine runs here and now, read from the configuration. It is the same
/// answer as [`program_in`], for a caller with no configuration in hand.
pub fn program() -> Option<PathBuf> {
    CONFIG.lock().ok().and_then(|config| program_in(&config))
}

/// Whether an engine is installed to render these documents with.
pub fn available() -> bool {
    CONFIG
        .lock()
        .ok()
        .is_some_and(|config| available_in(&config))
}

/// Whether an engine is installed to render these documents with, under `config`.
///
/// It exists because the question is asked from places that already hold the configuration —
/// the engine chain `office_formats::page_engine` walks under it, and `routing::readers_for`,
/// whose configuration is handed in for the same reason — and [`available`] takes that lock, so
/// a caller holding it asking `available` deadlocks on a mutex nobody else can take either. The
/// command-line Office engines answer the same way (`cli_office_render::available_in`), and so
/// does f3d (`f3d_render::available_in`).
pub fn available_in(config: &AppConfig) -> bool {
    program_in(config).is_some()
}

/// Whether a hover of a LibreOffice document asks for the whole document in one conversion
/// instead of the ranged first page: where a pin of this document would start in Full Mode
/// (see `AppConfig::pinned_document_starts_full`). The one conversion then answers both — the
/// hover draws its first page from the whole PDF, and the pin opens the same artifact without
/// a second launch — where a Full Mode pin of a page-only hover would otherwise commission
/// another conversion of a document LibreOffice paginates in full either way.
///
/// An Office document whose family `office_condense` handles never takes that road: its hover
/// is the condensed first page, and a Full Mode pin commissions the whole document on take-up
/// if it needs one. Asking for the whole document here would bypass condensing and make the
/// hover pay for every page again.
fn hover_asks_whole_in(config: &AppConfig) -> bool {
    config.pinned_document_starts_full()
}

/// Whether a hover of `path` asks for the whole document in one conversion: the Full Mode
/// one-conversion road (see [`hover_asks_whole_in`]) for the formats condensing does not
/// cover, never for an Office family it does.
fn hover_asks_whole_for(config: &AppConfig, path: &Path) -> bool {
    hover_asks_whole_in(config) && crate::engines::office_condense::family_of(path).is_none()
}

/// [`hover_asks_whole_for`] against the configuration in force.
fn hover_asks_whole(path: &Path) -> bool {
    CONFIG
        .lock()
        .map(|config| hover_asks_whole_for(&config, path))
        .unwrap_or(false)
}

/// The page already drawn for this version of the document, if there is one: a PDF the PDF path
/// reads the way it reads any other.
///
/// Nothing is started and nothing is waited on here. This is the question "has the engine
/// answered yet?" asked of the document cache — a preview is laid out from what it finds, and a
/// hover that is waiting for one keeps asking it until the answer is there (see [`request`]).
/// The page kept under this name is the hover's: its first page, where the conversion was
/// asked for one page (see [`convert_filter`]).
///
/// A whole artifact the hover asked for is the hover's page too: the first page of the whole
/// PDF is the page the card shows, so where the engine's own ranged name holds nothing the
/// whole document stands in for it (see `hover_asks_whole_in`).
pub fn rendered_page(path: &Path) -> Option<PathBuf> {
    if let Some(page) = document_cache::page(path, OfficeEngine::LibreOffice.as_str()) {
        if usable(&page) {
            return Some(page.path);
        }
    }

    if let Some(page) = document_cache::page(
        path,
        &document_cache::whole_engine(OfficeEngine::LibreOffice.as_str()),
    ) {
        if usable(&page) {
            return Some(page.path);
        }
    }

    None
}

/// The whole document already converted for this version of it, if there is one: the
/// artifact a pin opens in the PDF viewer, kept apart from the hover's first page under the
/// `-full` name (see `document_cache::whole_engine`).
pub fn whole_rendered_page(path: &Path) -> Option<PathBuf> {
    let page = document_cache::page(
        path,
        &document_cache::whole_engine(OfficeEngine::LibreOffice.as_str()),
    )?;

    usable(&page).then_some(page.path)
}

/// Whether the engine has already turned this version of the document down, under `config`:
/// a hover page is not in hand and neither conversion that would answer it is coming.
///
/// It is what a hover waiting on that document reads as "nothing is coming" — the spinner
/// comes down rather than running out its wait — and what keeps the launch from being paid for
/// a second time. A mark ages out, so a document that was undrawable for a while — locked, or
/// half-copied, or read while a filter was still being installed — is asked about again (see
/// `document_cache`).
///
/// A hover that asks for the whole document (see `hover_asks_whole_in`) is only turned down
/// once the whole conversion has been refused and the first-page fallback beside it as well
/// (see `rendered_whole_for_hover`): a whole refused alone leaves the first page still to try,
/// and one refused after the first page succeeded is answered by that page.
pub fn refused_in(config: &AppConfig, path: &Path) -> bool {
    if rendered_page(path).is_some() {
        return false;
    }

    let first_page_turned_down = document_cache::refused(path, OfficeEngine::LibreOffice.as_str());
    if hover_asks_whole_for(config, path) {
        first_page_turned_down && whole_refused(path)
    } else {
        first_page_turned_down
    }
}

/// Whether the engine has already turned this version of the document down.
pub fn refused(path: &Path) -> bool {
    match CONFIG.lock() {
        Ok(config) => refused_in(&config, path),
        Err(_) => document_cache::refused(path, OfficeEngine::LibreOffice.as_str()),
    }
}

/// Whether the engine has turned down the whole document for this version of it: a pin
/// waiting on that conversion reads it as the whole conversion not coming, and keeps the
/// hover's first page it already has (see `pdf_viewer::whole_pdf_is_owed`).
pub fn whole_refused(path: &Path) -> bool {
    document_cache::refused(
        path,
        &document_cache::whole_engine(OfficeEngine::LibreOffice.as_str()),
    )
}

/// Ask the engine for a page for `path`.
///
/// Where a pin would start in Full Mode (see `hover_asks_whole_for`), the hover asks for the
/// whole document in one conversion — its page is the first page of that PDF, and the pin then
/// opens the same kept artifact instead of commissioning a second conversion. Otherwise the
/// hover asks for its ranged first page on its own, as it always did, condensed where this app
/// can make one.
///
/// Nothing is waited on and nothing is answered: the conversion runs on the engine thread
/// below, and what a caller watches for is the page appearing in the folder it is kept in,
/// or the mark that says it is not coming. A hover that asked for one is replayed when it
/// is there.
pub fn request(path: &Path) {
    if hover_asks_whole(path) {
        request_whole_for_hover(path);
    } else {
        request_artifact(path, false);
    }
}

/// Ask for the whole document on a hover's behalf, where one conversion is to serve both the
/// hover's page and the pin's whole document (see `hover_asks_whole_in`).
fn request_whole_for_hover(path: &Path) {
    if !crate::formats::libre_formats::engine_page_kind(path).is_some() || !available() {
        return;
    }
    if rendered_page(path).is_some() || refused(path) {
        return;
    }

    schedule(path, |document| {
        rendered_whole_for_hover(document);
    });
}

/// Ask the engine for the whole document for `path`, for a pin that will open it in the PDF
/// viewer: the same ask with the whole artifact named, kept apart from the hover's first
/// page (see [`whole_rendered_page`]).
pub fn request_whole(path: &Path) {
    request_artifact(path, true);
}

fn request_artifact(path: &Path, whole: bool) {
    if !crate::formats::libre_formats::engine_page_kind(path).is_some() || !available() {
        return;
    }
    let kept = if whole {
        whole_rendered_page(path)
    } else {
        rendered_page(path)
    };
    let turned_down = if whole {
        whole_refused(path)
    } else {
        refused(path)
    };
    if kept.is_some() || turned_down {
        return;
    }

    schedule(path, move |document| {
        rendered(document, whole);
    });
}

/// Put one conversion of `path` on the engine thread.
///
/// An engine that has been inside one conversion for longer than any of them takes has stopped
/// answering, so it is ended here rather than queued behind: what that frees is the seat this
/// request needs, and the core the stuck one was holding.
///
/// A request for the document already being drawn is that request. One that arrives while
/// another waits replaces it, the way the loader's slot does: the newest hover is the one the
/// pointer is on, and a document whose hover has gone is one nobody is waiting for.
fn schedule(path: &Path, work: impl FnOnce(&Path) + Send + 'static) {
    end_hung_engine();

    if supervisor::running_source(Adapter::LibreOffice).as_deref() == Some(path) {
        return;
    }

    let document = path.to_path_buf();
    WORKER.request(move || {
        // Whatever the engine answers — a page, or a conversion that wrote none — it is
        // answered in the folder the pages are kept in, which is what the hover waiting
        // on this document is watching. A panic is contained here for the same reason
        // the loader contains one: one document's failure is that document's, and the
        // thread goes on to the next hover — a thread that died on one document would
        // take every document after it with it, in silence.
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| work(&document)));
    });
}

/// The thread conversions run on, and the one document waiting behind whatever is being drawn
/// now. It is the one adapter of the four with anything to do between runs — a kept engine has
/// to be let go of — so the tick is its own rather than the wait the other three have (see
/// `on_idle`).
static WORKER: Lazy<Worker> = Lazy::new(|| Worker::new(Some(on_idle)));

/// What the engine thread does when nothing is being asked of it, which is the only thread
/// there is to do it: an engine that is kept is let go of by the thread that would otherwise
/// be holding it, and nobody else ever looks at the idle setting at all.
///
/// The idle time is looked at when the slot is found empty rather than when a wait has run
/// out, so a request arriving at the same moment a kept engine's idle time runs out can find
/// the engine already let go — which is where it would be within a second either way, and a
/// request arriving means a hover is asking for it.
///
/// The thread is woken on a clock only while a kept engine is alive and its setting can expire;
/// with none kept, or one kept indefinitely, it waits on its slot until a document is asked for.
fn on_idle() -> Option<Duration> {
    let_go_if_expired();

    kept_pid()?;
    match kept_idle()? {
        EngineIdle::Indefinite => None,
        EngineIdle::Away | EngineIdle::Seconds(_) => Some(KEPT_IDLE_TICK),
    }
}

/// End a conversion that has outrun the engine's give-up.
///
/// Ending the process a conversion is waiting on is what ends the wait: the engine thread
/// reads it as a conversion that wrote no page, writes the mark that says so beside where
/// the page would have been, and releases the seat for the document behind it. What the
/// caller here is left with is a hung engine that costs nothing — no core, no seat — and
/// the answer it would have reached anyway.
///
/// The engine thread holds the same bound over the conversion it is inside, so this is the
/// same rule reached from the other side: a document asked for behind a hung engine ends it
/// at the moment it is asked for rather than waiting for the thread to notice.
///
/// This is the one of the four whose give-up is not the ending of a process and nothing
/// else, which is why it asks for the id rather than for the ending: what a conversion that
/// has outrun its bound is ended by is the engine rather than the process that asked it for a
/// page — a page handed to an engine that is being kept is drawn inside it, so ending the
/// launch alone would leave the engine spinning on the same document with the seat still
/// held. It is let go of here, and the document behind it is answered by the engine that
/// starts in its place.
fn end_hung_engine() {
    if let Some(pid) = supervisor::hung(Adapter::LibreOffice, engine_give_up()) {
        let_go();

        // The launcher is what is recorded against the run, and the engine behind it is what holds
        // the document and the core: both are ended here, the engine first, before the launcher's
        // record goes.
        end_the_engine_behind(pid);
        // Verified by name and start time before anything is ended, like every other
        // process this app holds a record of.
        crate::app::engine_processes::terminate_owned(pid);
    }
}

/// The engine this app is keeping, and when it last drew a page: the process holding it,
/// which is what it is let go by, and the moment the idle setting counts from.
struct Kept {
    pid: u32,
    idle_since: Instant,
}

static KEPT: Lazy<Mutex<Option<Kept>>> = Lazy::new(|| Mutex::new(None));

/// The profile the engine runs under: one of this app's own, beside the document it holds, so
/// that a LibreOffice the user has open is untouched by a conversion and its documents by this
/// app's engine. One string, made once and used by everything that runs the engine: a launch
/// only finds the instance to hand its work to when the profile it names is the one that
/// instance was started with, character for character.
fn profile_url(folder: &Path) -> String {
    let profile = folder.join("profile");
    format!("file:///{}", profile.to_string_lossy().replace('\\', "/"))
}

/// The document the kept engine holds, written when it is wanted: a stub of this app's own,
/// beside the profile, which is what makes the instance a running one rather than one that
/// yields its profile to the next launch (see the module docs).
fn holder_document() -> Option<PathBuf> {
    let folder = workspace()?;
    std::fs::create_dir_all(&folder).ok()?;

    // It is not written over an engine that has it open: what the engine holds is its
    // business while it holds it, and a file changed under a document is a document that
    // offers to reload itself.
    let holder = folder.join(HOLDER_NAME);
    if !holder.is_file() {
        write_holder(&holder)?;
    }

    Some(holder)
}

/// Write the stub the engine holds, over whatever is there.
fn write_holder(holder: &Path) -> Option<()> {
    std::fs::write(holder, HOLDER_DOCUMENT).ok()
}

/// The lock file LibreOffice keeps beside a document it has open, which is what says the
/// engine has hold of its own: `.~lock.<name>#`, written where the document is.
fn lock_file(document: &Path) -> PathBuf {
    let name = document
        .file_name()
        .map(|name| name.to_string_lossy().to_string())
        .unwrap_or_default();

    document.with_file_name(format!(".~lock.{name}#"))
}

/// How long past its last page the engine is kept, or `None` for a setting that keeps none
/// at all — the `Never (0 seconds)` of the tray's `Office Engine TTL`, which is an engine per
/// document, exactly as every document was drawn before there was a setting.
///
/// It is the one Office setting, asked here beside Microsoft Office's worker: whichever
/// Office engine a document is drawn by, the same idle time bounds the process this app
/// holds between hovers (see `office_render`).
///
/// Every other value is the setting the engine is kept by, and which clock decides it is the
/// value's own answer: `Away` is the AFK timer (see `EngineIdle`, `let_go_if_expired`).
fn kept_idle() -> Option<EngineIdle> {
    let idle = CONFIG
        .lock()
        .map(|config| config.office_engine_idle)
        .unwrap_or(EngineIdle::Away);

    (idle != EngineIdle::Seconds(0)).then_some(idle)
}

/// The process holding the engine being kept, where there is one and it is still running.
///
/// An engine that is gone — ended by a user, crashed, or given up on — is not kept: what is
/// held is struck off and the next document starts another, so a machine that ends the
/// engine some other way costs a launch and never a preview.
fn kept_pid() -> Option<u32> {
    let pid = KEPT
        .lock()
        .ok()
        .and_then(|kept| kept.as_ref().map(|kept| kept.pid))?;

    if crate::app::engine_processes::is_running(pid) {
        return Some(pid);
    }

    let_go();
    None
}

/// Make sure an engine is being kept, and answer the process holding it.
///
/// It is called before a conversion, so that the page is asked of the engine being kept
/// rather than of a second one started beside it, and what it answers with is the process a
/// caller waits on before asking (see `wait_until_ready`). A setting that keeps no engine
/// answers with nothing, and the conversion is the launch it has always been.
#[cfg(test)]
fn keep_engine(program: &Path) -> Option<u32> {
    try_keep_engine(program).ok().flatten()
}

/// The same, telling a conversion whether a kept engine should have been had but could not
/// because the previous one was not confirmed gone: `Err(())` refuses the conversion rather than
/// putting a second engine on a profile the first may still hold.
fn try_keep_engine(program: &Path) -> Result<Option<u32>, ()> {
    if kept_idle().is_none() {
        return Ok(None);
    }

    if let Some(pid) = kept_pid() {
        return Ok(Some(pid));
    }

    start_kept_engine(program)
}

/// Start the engine the setting keeps, holding this app's own stub document.
///
/// The process is recorded the way every engine this app starts is recorded: it is put in
/// the job that ends with the app, and written down so that a run which never got to end it
/// is answered for by the next one. It is also left running rather than waited on — what
/// holds it is the document it has open.
fn start_kept_engine(program: &Path) -> Result<Option<u32>, ()> {
    let Some(folder) = workspace() else {
        return Ok(None);
    };
    let Some(holder) = holder_document() else {
        return Ok(None);
    };

    // One engine at a time is what one profile allows: an engine this app still holds — one
    // being let go of, or one a run never got to end — is ended and waited for here, so that
    // the instance about to hold the document is not starting beside another one. It is the
    // same rule the Office tier keeps a family to, and the same call. **Both checks are read**:
    // a profile one old engine has not answered for is not one a replacement may start on.
    let behind_gone = crate::app::engine_processes::end_recorded(ENGINE_BIN_IMAGE);
    let launcher_gone = crate::app::engine_processes::end_recorded(ENGINE_IMAGE);
    if !behind_gone || !launcher_gone {
        return Err(());
    }

    // A lock file left by an engine that was let go of is not this one's, and what a wait
    // reads is whether *this* engine has the document open: the mark goes before it starts,
    // so that it means something when it comes back.
    std::fs::remove_file(lock_file(&holder)).ok();

    let Some(child) = supervisor::hidden_command(program)
        .arg("--headless")
        .arg("--norestore")
        .arg(format!("-env:UserInstallation={}", profile_url(&folder)))
        .arg(&holder)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .ok()
    else {
        return Ok(None);
    };

    crate::app::engine_processes::record(ENGINE_IMAGE, child.id());

    if let Ok(mut kept) = KEPT.lock() {
        *kept = Some(Kept {
            pid: child.id(),
            idle_since: Instant::now(),
        });
    }

    Ok(Some(child.id()))
}

/// Whether the engine has its own document open yet, waiting for it while it starts.
///
/// A conversion asked for before then starts a second engine beside the first rather than
/// being handed to it, so the wait is what keeps the setting's promise; it is bounded, and
/// an engine whose process is already gone is not waited for at all. A wait that ends
/// either way answers with whether the engine is ready, which is what a caller decides
/// nothing on: the conversion is asked for regardless, and what differs is whether it is
/// the engine's or a fresh one's.
fn wait_until_ready(pid: u32) -> bool {
    let Some(holder) = holder_document() else {
        return false;
    };

    let ready = wait_until_ready_for(pid, &holder, READY_WAIT);
    // Whatever the wait answered, the engine behind the launcher is on the machine now or
    // soon will be, and what a run that never gets to end it leaves is that one.
    let _ = track_engine_child(pid);

    ready
}

fn wait_until_ready_for(pid: u32, holder: &Path, bound: Duration) -> bool {
    let lock = lock_file(holder);
    let deadline = Instant::now() + bound;

    loop {
        if lock.is_file() {
            return true;
        }
        if !crate::app::engine_processes::is_running(pid) || Instant::now() >= deadline {
            return false;
        }

        std::thread::sleep(READY_POLL);
    }
}

/// Say that the engine has just drawn a page, which is what the idle setting counts from.
fn touch_engine() {
    if let Ok(mut kept) = KEPT.lock() {
        if let Some(kept) = kept.as_mut() {
            kept.idle_since = Instant::now();
        }
    }
}

/// Let the engine go: end it, and stop calling it kept.
///
/// Both halves of the instance are ended: the launcher this app started, which is the process
/// that is recorded and that the job and the next run's reaper answer for, and the engine
/// behind it, which is what holds the document and what a conversion is handed to. Ending the
/// launcher alone was measured to leave an engine running with a document open and nothing
/// holding it, which is a few hundred megabytes kept for a setting that said otherwise.
///
/// The engine being let go of is one this app started — an instance the user opened is not
/// recorded here and is never one of these.
fn let_go() {
    let kept = KEPT.lock().ok().and_then(|mut kept| kept.take());

    if let Some(kept) = kept {
        // The engine behind the launcher goes first, because it is the half that holds the
        // document and the half the setting is about; the launcher is what carries the record
        // and what is left of the instance once its engine is gone.
        end_the_engine_behind(kept.pid);

        let created = crate::app::engine_processes::recorded_created(kept.pid);
        crate::app::engine_processes::terminate_owned(kept.pid);

        // A record is dropped only once the process it names is confirmed gone. The launcher's
        // record staying on when it has not answered keeps the next start from putting another
        // engine on the same profile (see `start_kept_engine`).
        if let Some(created) = created.filter(|created| *created != 0) {
            if crate::app::engine_processes::wait_until_gone(
                kept.pid,
                Some(created),
                Duration::from_secs(2),
            ) {
                crate::app::engine_processes::forget(kept.pid);
            }
        }
    }
}

/// End the engine behind a launcher this app started, where it is there, and drop its record.
///
/// A `--convert-to` launch runs the engine as a child of the small process that is spawned,
/// waited on and recorded, and it is the child that holds the document and the one a give-up has
/// to reach. It is found by its parent, so an engine a kept instance is holding — a child of that
/// instance's own launcher — is never one of these.
fn end_the_engine_behind(launcher: u32) {
    let root_created = crate::app::engine_processes::process_created(launcher)
        .or_else(|| crate::app::engine_processes::recorded_created(launcher))
        .unwrap_or(0);
    let descendants = crate::app::engine_processes::descendants_of(launcher, root_created);

    // Deepest first, every descendant verified by its own image and start time (each one at or
    // after its parent). This reaches an `oosplash.exe` wrapper, a nested `soffice.bin`, and
    // anything else the launcher's tree started.
    for fact in &descendants {
        crate::app::engine_processes::terminate_verified(fact.pid, &fact.image, Some(fact.created));
    }

    // A record goes only once the process it names is confirmed gone.
    let deadline = Instant::now() + Duration::from_secs(2);
    for fact in &descendants {
        let left = deadline.saturating_duration_since(Instant::now());
        if crate::app::engine_processes::wait_until_gone(fact.pid, Some(fact.created), left) {
            crate::app::engine_processes::forget(fact.pid);
        }
    }
}

/// The engine behind the launcher this app started, where it is there: LibreOffice runs the
/// application itself as a child of the small process that is started, and the child is what
/// holds the document — the instance a conversion is handed to.
fn engine_child(launcher: u32) -> Option<u32> {
    crate::app::engine_processes::processes_named_by_parent(ENGINE_BIN_IMAGE, launcher)
        .first()
        .copied()
}

/// Take the engine behind the launcher into the same record the launcher is in.
///
/// The record is what answers for a process a run never got to end — a crash, a kill — and
/// the launcher alone does not answer for the engine: what holds the document is the child,
/// and a run that is gone leaves that one running until it is reached. It is written down
/// beside its launcher as soon as it is there, which is what the wait below is watching for.
fn track_engine_child(launcher: u32) -> Option<u32> {
    let pid = engine_child(launcher)?;
    crate::app::engine_processes::record(ENGINE_BIN_IMAGE, pid);
    Some(pid)
}

/// Whether the kept engine is let go: `idle` has expired and, where that is the away timer, the
/// local preview is not showing a document LibreOffice draws.
///
/// `Away` spares the engine while the hover or pin on this process's screen is showing one of its
/// documents; once that is hidden, closed or switched to another file the engine is let go.
/// `Seconds` and `Indefinite` keep their own answers unchanged.
fn the_kept_engine_is_let_go(idle: EngineIdle, idle_for: Duration) -> bool {
    crate::app::afk::engine_is_idle(idle, idle_for)
        && !(idle == EngineIdle::Away && local_preview_uses_libreoffice())
}

/// Whether this process's own hover or pin preview is showing a document LibreOffice draws.
///
/// **This process's preview only**, so a detached window spares the engine its own pin is drawn
/// by and never one another process is showing.
fn local_preview_uses_libreoffice() -> bool {
    crate::ui::preview_window::a_local_preview_shows(crate::ui::preview_window::libreoffice_draws)
}

/// Let the engine go once it is time, which is one of two questions rather than one.
///
/// It is the engine thread that looks, once a second while it waits for documents: nothing
/// else runs between hovers, and an engine that is never let go of is a process left on the
/// machine for a setting that said otherwise.
///
/// Which question is asked is the TTL setting. `Away` — the way this starts — honours the AFK
/// timer on both clocks: the user may be somewhere else, or the engine may have gone the
/// timer itself without drawing a page — a per-engine cap, so hovering unrelated files does
/// not keep it warm forever. The document a local hover or pin is still showing is spared
/// until it goes. A time is how long the engine is kept after its last page, and
/// `Never (0 seconds)` — the bottom of the list — lets go of an engine that is already running
/// the moment it is looked at.
fn let_go_if_expired() {
    let Some(idle) = kept_idle() else {
        let_go();
        return;
    };

    let idle_for = KEPT
        .lock()
        .ok()
        .and_then(|kept| kept.as_ref().map(|kept| kept.idle_since.elapsed()));
    let Some(idle_for) = idle_for else {
        return;
    };

    if the_kept_engine_is_let_go(idle, idle_for) {
        let_go();
    }
}

/// The one-conversion hover of a LibreOffice document whose pins start in Full Mode: the whole
/// document is converted first and kept under its `-full` name — which is the hover's page as
/// much as the pin's document — and where that conversion is turned down the ranged first
/// page is asked for instead, under the engine's own name.
///
/// A whole conversion refused while the first page still works is answered by that first
/// page: the whole conversion is a way to answer both in one launch, never a reason to show
/// nothing where a page could be drawn. A pin of such a document reads the whole refusal and
/// keeps the first page standing (see `pdf_viewer::whole_pdf_is_owed`).
fn rendered_whole_for_hover(path: &Path) -> Option<PathBuf> {
    if let Some(kept) = rendered_page(path) {
        return Some(kept);
    }
    let whole_turned_down = || whole_refused(path);
    let both_turned_down =
        || document_cache::refused(path, OfficeEngine::LibreOffice.as_str()) && whole_turned_down();
    if both_turned_down() {
        return None;
    }

    let program = program()?;

    // One engine at a time, and the seat is held across the conversion: LibreOffice's
    // profile is a single seat, so a second run beside the first would wait on it anyway.
    // A conversion in flight has had its chance by the give-up, so the seat is waited for
    // with the conversion ended rather than for as long as the bound below allows.
    end_hung_engine();

    let _seat = CONVERTING.lock().ok()?;
    if let Some(kept) = rendered_page(path) {
        return Some(kept);
    }
    if both_turned_down() {
        return None;
    }

    if !whole_turned_down() {
        if let Some(page) = convert(&program, path, true) {
            return Some(page.path);
        }
        document_cache::refuse(path, &artifact_engine(true));
    }

    if !document_cache::refused(path, OfficeEngine::LibreOffice.as_str()) {
        if let Some(page) = convert(&program, path, false) {
            return Some(page.path);
        }
        document_cache::refuse(path, &artifact_engine(false));
    }

    None
}

/// Convert a document whose page is not kept yet, and keep what the engine drew.
///
/// The answer is the file the page is kept as; a document the engine would not draw is answered
/// with nothing, and that is written down so the launch is not paid for twice. `whole` names
/// which artifact is drawn — the hover's first page, or the whole document a pin opens — and
/// a refusal is marked under the artifact it was refused for, so a whole document a pin
/// could not have does not refuse the hover its first page.
fn rendered(path: &Path, whole: bool) -> Option<PathBuf> {
    let program = program()?;
    if let Some(page) = kept_page(path, whole) {
        return Some(page);
    }
    let turned_down = if whole {
        whole_refused(path)
    } else {
        refused(path)
    };
    if turned_down {
        return None;
    }

    // One engine at a time, and the seat is held across the conversion: LibreOffice's
    // profile is a single seat, so a second run beside the first would wait on it anyway.
    // A conversion in flight has had its chance by the give-up, so the seat is waited for
    // with the conversion ended rather than for as long as the bound below allows.
    end_hung_engine();

    let _seat = CONVERTING.lock().ok()?;
    if let Some(page) = kept_page(path, whole) {
        return Some(page);
    }
    let turned_down = if whole {
        whole_refused(path)
    } else {
        refused(path)
    };
    if turned_down {
        return None;
    }

    let Some(page) = convert(&program, path, whole) else {
        // An engine that would not draw this document is not asked again for a while: what it
        // answered is written down where the page it did not write would have been.
        document_cache::refuse(path, &artifact_engine(whole));
        return None;
    };

    Some(page.path)
}

/// The name the artifact drawn for `whole` is kept under (see `document_cache::whole_engine`).
fn artifact_engine(whole: bool) -> String {
    if whole {
        document_cache::whole_engine(OfficeEngine::LibreOffice.as_str())
    } else {
        OfficeEngine::LibreOffice.as_str().to_owned()
    }
}

/// The page kept for this document, where the engine has drawn one for this version of it and
/// it can be read: the hover's first page, or the whole document where `whole`.
///
/// The header is the check rather than a re-conversion: what is read back is a file this app
/// wrote, and a file that is not a PDF is not a page.
fn kept_page(path: &Path, whole: bool) -> Option<PathBuf> {
    let page = document_cache::page(path, &artifact_engine(whole))?;

    usable(&page).then_some(page.path)
}

/// Whether a kept page is there and is a PDF.
fn usable(page: &Page) -> bool {
    let Ok(mut file) = std::fs::File::open(&page.path) else {
        return false;
    };
    let mut header = [0u8; 5];
    std::io::Read::read_exact(&mut file, &mut header).is_ok() && &header == b"%PDF-"
}

/// The filter a conversion is asked with: the whole document where `whole`, and its first
/// page where not — a hover shows one page, and laying out the rest of a large document is
/// the wait the hover pays for nothing.
///
/// The page range is the typed-JSON option form (`{"PageRange":{"type":"string",…}}`): the
/// plain forms — `{"PageRange":"1"}` and `PageRange=1` — are silently ignored and convert
/// the whole document anyway, which is a range nobody can tell did not range until the
/// conversion is timed. The one filter serves every family this engine is asked about,
/// spreadsheets included: `draw_pdf_Export` with a page range gives the same first page
/// `calc_pdf_Export` gives on a workbook (verified against a two-sheet one).
fn convert_filter(whole: bool) -> &'static str {
    if whole {
        "pdf:draw_pdf_Export"
    } else {
        "pdf:draw_pdf_Export:{\"PageRange\":{\"type\":\"string\",\"value\":\"1\"}}"
    }
}

/// Convert `source` into a page, by running the engine the way a user would: headless, with a
/// profile of this app's own so that a LibreOffice the user has open is untouched, and with a
/// wait that ends rather than holding a hover for good.
///
/// A hover's first page is drawn from a condensed first-pages copy of an Office document when
/// one can be made; a whole-document conversion (a pin, or a hover that asks for the whole PDF)
/// always uses the original. The original `source` stays the document every cache key, log and
/// refusal names; only the engine's input argument changes.
fn convert(program: &Path, source: &Path, whole: bool) -> Option<Page> {
    let folder = workspace()?;
    let stage = folder.join("stage");
    // Whatever a run before this one left behind is not read: the engine names what it
    // writes after what it was given, and only the file of this conversion is looked for.
    std::fs::remove_dir_all(&stage).ok();
    std::fs::create_dir_all(&stage).ok()?;
    let _stage_guard = supervisor::TempDirGuard::new(stage.clone());

    let condensed = crate::engines::office_condense::family_of(source).and_then(|family| {
        crate::engines::office_condense::prepare_for_request(source, family, &stage, whole)
    });
    let mut condensed_guard = condensed
        .as_ref()
        .map(|path| supervisor::TempFileGuard::new(path.clone()));

    let mut page = convert_attempt(
        program,
        condensed.as_deref().unwrap_or(source),
        source,
        whole,
        &folder,
        &stage,
    );

    // A condensed copy the engine would not draw is this attempt's failure, not the
    // document's: ask for the original in its place before anything is refused.
    if page.is_none() && condensed.is_some() {
        drop(condensed_guard.take());
        std::fs::remove_dir_all(&stage).ok();
        std::fs::create_dir_all(&stage).ok()?;
        page = convert_attempt(program, source, source, whole, &folder, &stage);
    }

    let page = page?;
    document_cache::store(source, &artifact_engine(whole), PageKind::Pdf, &page)
}

/// One run of the engine for `input`, keeping `source` as the document the in-flight record
/// names. `input` is either `source` itself or the condensed copy written for this hover.
fn convert_attempt(
    program: &Path,
    input: &Path,
    source: &Path,
    whole: bool,
    folder: &Path,
    stage: &Path,
) -> Option<Vec<u8>> {
    let profile_url = profile_url(folder);

    // The engine the setting keeps holds a document of this app's own, and a page asked for
    // beside it is drawn by it rather than by an engine started for this one document. A
    // request made before it has that document open starts a second engine beside the first
    // — the one thing keeping an engine is not for — so what the wait is for is the engine
    // that is starting. The page is asked for either way: what differs is whose engine draws
    // it.
    let kept_engine = match try_keep_engine(program) {
        Ok(kept_engine) => kept_engine,
        // A setting that keeps an engine but whose old one is still on the profile: starting
        // another engine or a one-off converter on that profile is exactly what one-engine-per-
        // profile forbids, so this document is refused until the old engine answers.
        Err(()) => return None,
    };
    if let Some(pid) = kept_engine {
        wait_until_ready(pid);
    }

    let mut child = supervisor::hidden_command(program)
        .arg("--headless")
        .arg("--norestore")
        .arg(format!("-env:UserInstallation={profile_url}"))
        .arg("--convert-to")
        .arg(convert_filter(whole))
        .arg("--outdir")
        .arg(stage)
        .arg(input)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .ok()?;

    // A process this app started is put in the job every other engine is put in, and held
    // in a record beside it: one that outlives the app does not outlive it by much, one
    // that is given up on is ended by name and id wherever it is asked about from, and one
    // a run never got to end is answered for by the next run's reaper.
    crate::app::engine_processes::record(ENGINE_IMAGE, child.id());

    // What the engine is drawing, published for the threads that may decide it has stopped
    // answering while this one waits.
    supervisor::begin(Adapter::LibreOffice, source, child.id());

    // The conversion's own bound, which is the same give-up every other thread reads: a
    // document still being drawn and an engine that has stopped drawing look the same from
    // the outside, and time is what tells them apart.
    //
    // A conversion handed to a kept engine runs inside it; one with no kept engine to go to is
    // the one-off launch whose engine is the launcher's own child, and that child is tracked and
    // ended with the launcher when the bound runs out (see `wait_for_a_conversion`).
    let (drawn, engine) = match kept_engine {
        Some(_) => {
            let drew = supervisor::wait(&mut child, engine_give_up(), CONVERSION_POLL);
            if drew.is_none() {
                // The conversion outran its bound waiting on the kept engine: let the kept
                // engine go directly rather than leaving it spinning on the same document.
                let_go();
            }
            (drew.is_some(), None)
        }
        None => wait_for_a_conversion(&mut child, engine_give_up()),
    };

    supervisor::stop(Adapter::LibreOffice);
    crate::app::engine_processes::forget(child.id());
    if let Some(engine) = engine {
        if !crate::app::engine_processes::is_running(engine) {
            crate::app::engine_processes::forget(engine);
        }
    }

    // Whatever the engine made of the document, it has drawn what it was going to draw: the
    // idle time the setting names counts from here.
    touch_engine();

    if !drawn {
        return None;
    }

    // The engine names what it wrote after what it was given, in the folder it was told —
    // and the name is the document's own, dots and all, which is why it is appended to
    // rather than replaced: a file called `drawing.v2.cdr` is written as
    // `drawing.v2.pdf`, not as `drawing.pdf`.
    let stem = input.file_stem()?;
    let written =
        supervisor::TempFileGuard::new(stage.join(format!("{}.pdf", stem.to_string_lossy())));
    let page = supervisor::read_file_within_budget(
        written.path(),
        crate::config::config::decode_budget_bytes(),
    )?;
    if !page.starts_with(b"%PDF-") {
        return None;
    }

    Some(page)
}

/// Wait for a one-off conversion, tracking the engine behind the launcher and ending it with the
/// launcher when the conversion outruns the give-up.
///
/// `supervisor::wait` ends only the process it is handed, and a `--convert-to` launch runs the
/// engine itself as that process's child: a conversion given up on there left `soffice.bin`
/// running with the document still open. The child is looked for while the conversion runs, so it
/// is recorded for a run that never gets to end it and is there to end wherever the bound is hit.
fn wait_for_a_conversion(
    child: &mut std::process::Child,
    give_up: Duration,
) -> (bool, Option<u32>) {
    let launcher = child.id();
    let deadline = Instant::now() + give_up;
    let mut engine = None;

    loop {
        if engine.is_none() {
            engine = track_engine_child(launcher);
        }
        match child.try_wait() {
            Ok(Some(_)) => return (true, engine),
            Ok(None) if Instant::now() < deadline => std::thread::sleep(CONVERSION_POLL),
            _ => {
                end_the_engine_behind(launcher);
                let _ = child.kill();
                let _ = child.wait();
                return (false, engine);
            }
        }
    }
}

/// The one conversion running at a time, for the reason the engine has one profile.
static CONVERTING: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));

/// Clear a stage folder a previous run's conversion left behind, unless this run is converting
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

#[cfg(test)]
mod tests;
