use std::path::{Path, PathBuf};
use std::sync::atomic::Ordering;

use super::api::{
    draws, drop_placement, note_document_failed, owed, showing_path, wake_engine_thread, wanted,
    Area, Placement, Wanted, ENGINE, PLACED, PLACE_ASKED, WANTED, WANTED_GENERATION,
};
use super::engine::{begin_shutting_down, shutting_down, trace, Command, Engine};
use super::environment::{file_url, user_data_folder};

use crate::app::engine_processes;
use crate::config::config::TransparentBackground;
use crate::formats::text_formats;
use crate::readers::font_preview;

/// Wrapper page that draws a document as an `<img>` filling the engine window; returns
/// `(page path, file:// URL with ?v=<version>)`.
///
/// WHY a wrapper: a standalone SVG is drawn at the size it asks for (120 px stays 120 px), while
/// the layout sizes the engine window from the display-room share `vector_scale` names
/// (`src/ui/preview_window/preview_scale.rs::scale_of_kind` -> `fit_reduced`). An `<img>` is
/// scaled to its box whatever its own size, so `object-fit:contain` in a full-window page makes
/// window and document the same size at every scale.
///
/// CONTRACT: an SVG loaded through `<img>` is animated (SMIL) but never scripted and loads no
/// external resource (no sibling file, no URL); Chromium parses it as an XML image document
/// rather than as markup merged into this page. HTML is the one kind this engine runs as a page
/// (`html_page`).
///
/// UNIT: `version` is the document mtime in ms
/// (`src/engines/webview_preview/environment.rs::file_version`); it is in the image URL and the
/// page URL (`?v=`), so an edit is a new URL and the browser cache cannot answer with a stale
/// document. The page file lives in this run's profile folder
/// (`src/engines/webview_preview/environment.rs::user_data_folder`), named
/// `frame-<background>.html` — one per backdrop, overwritten by each hover.
///
/// Checkerboard backdrop is painted by the page (`checkerboard_style`): the engine controller
/// takes only one colour, whose mid grey stands behind the squares until the page paints them
/// (`src/engines/webview_preview/environment.rs::background_color`).
pub(super) fn frame_page(
    path: &Path,
    version: u64,
    background: TransparentBackground,
) -> Option<(PathBuf, String)> {
    let document = file_url(path)?;
    // GOTCHA: the backdrop is part of the page filename (`frame-<bg>.html`): checkerboard is
    // painted by the page, so a backdrop change must be a new URL, not the old URL answered from
    // browser cache with the previous squares.
    let page = user_data_folder().join(format!("frame-{}.html", background.as_str()));

    let html = frame_html(&document, version, background);

    write_page(&page, &html, version)
}

/// Opening markup shared by all three page builders: doctype, UTF-8 charset, title, and
/// `html,body{margin:0;padding:0;height:100%;overflow:hidden}` so the page fills the window
/// rather than scrolling.
///
/// The `style` element is left open on purpose; each builder appends its rules and `</style>`
/// (`frame_html`, `html_page`, `specimen_html`).
const PAGE_HEAD: &str = "<!doctype html><meta charset=\"utf-8\"><title>preview</title>\
     <style>html,body{margin:0;padding:0;height:100%;overflow:hidden}";

/// Markup for `frame_page`: full-window `<img>` of `document` (already a `file://` URL) at
/// `?v=<version>` with `object-fit:contain`, `NO_INTERACTION_STYLE` and optional checkerboard.
///
/// WHY URL rather than path: pure markup stays testable without writing the shared page file —
/// `frame-<bg>.html` is one file per backdrop, so concurrent hovers/tests would otherwise read
/// each other's page. `version` is in both the image URL and the page URL (`write_page`), so
/// neither is served from cache across an edit.
pub(super) fn frame_html(
    document: &str,
    version: u64,
    background: TransparentBackground,
) -> String {
    format!(
        "{PAGE_HEAD}\
         img{{display:block;width:100%;height:100%;object-fit:contain}}</style>\
         <style>{no_interaction}</style>\
         {checkerboard}\
         <img src=\"{}?v={version}\" draggable=\"false\" alt=\"\">",
        escape_attribute(document),
        checkerboard = checkerboard_style(background),
        no_interaction = NO_INTERACTION_STYLE
    )
}

/// Wrapper page for an HTML preview: full-window `<iframe>` of the document itself with
/// `sandbox="allow-same-origin allow-scripts"` — the only previewed kind that runs.
///
/// CONTRACT: `allow-same-origin` keeps the frame's relative stylesheets/pictures loading (an
/// opaque-origin frame comes up unstyled); `allow-scripts` lets a self-drawing or WebGL page
/// render. Every way out is withheld by omission: popups, forms, top navigation (no
/// `allow-popups`/`allow-forms`/`allow-top-navigation`) and full screen (no `allowfullscreen`, so
/// a page asking to go full screen is refused). `api::BROWSER_ARGUMENTS` carries no
/// `--autoplay-policy=no-user-gesture-required` and no `--allow-file-access-from-files` (audio
/// needs a gesture; no local-file reads), and its `--host-resolver-rules="MAP * ~NOTFOUND"`
/// blocks links out.
///
/// WHY the two allowances do not let the frame reach its wrapper: the wrapper is a file in this
/// run's profile folder and the document is another file, and Chromium gives each `file://`
/// document its own origin without `--allow-file-access-from-files`, so a running document
/// reaches its own file and no further.
///
/// Page filename is `html-<bg>-<path_identity(path)>.html`; the iframe URL carries
/// `?v=<version>` (`write_page`) and `page_url` is escaped with `escape_attribute`.
pub(super) fn html_page(
    path: &Path,
    version: u64,
    background: TransparentBackground,
) -> Option<(PathBuf, String)> {
    let page_url = file_url(path)?;
    let page = user_data_folder().join(format!(
        "html-{}-{}.html",
        background.as_str(),
        path_identity(path)
    ));

    let html = format!(
        "{PAGE_HEAD}\
         iframe{{display:block;width:100%;height:100%;border:0}}</style>\
         {checkerboard}\
         <iframe src=\"{}?v={version}\" sandbox=\"allow-same-origin allow-scripts\" title=\"\"></iframe>",
        escape_attribute(&page_url),
        checkerboard = checkerboard_style(background)
    );

    write_page(&page, &html, version)
}

/// Target-path hash folded into the HTML wrapper filename (`html-<bg>-<hash>.html`).
///
/// WHY: one wrapper path per target, so hovering page A then page B is two URLs rather than one
/// file rewritten under a browser that already cached A; `version` distinguishes one file from
/// itself, not two files from each other. `crate::cache::StableHasher` is fixed-key SipHash-2-4
/// (stable across runs, machines and Rust releases), unlike `DefaultHasher`'s per-process keys.
fn path_identity(path: &Path) -> u64 {
    use std::hash::{Hash, Hasher};

    let mut hasher = crate::cache::StableHasher::new();
    path.hash(&mut hasher);
    hasher.finish()
}

/// Specimen page for a font: the font (or, for a `.ttc`, the extracted face) loaded through
/// `@font-face`, the lines its character map covers (`font_preview::probe_face`) under the title
/// from its `name` table.
///
/// `font_preview::browser_source` returns `path` for a single-face font, or writes the
/// `specimen.face` face into `<profile>/fonts/` named for the file, its version stamp and face
/// (`src/readers/font_preview/specimen.rs::browser_source`). Font sizes and spacing in the page
/// are viewport units (`vh`/`vw`), so the window the layout planned (display-room share from
/// `font_scale`: `src/ui/preview_window/preview_scale.rs::scale_of_kind`) is the size the type is
/// drawn at.
///
/// GOTCHA: the page filename is `font-<bg>-<specimen.face>.html` — per backdrop and face, not per
/// font — so two different fonts overwrite the same file.
pub(super) fn font_page(
    path: &Path,
    version: u64,
    background: TransparentBackground,
    face: usize,
) -> Option<(PathBuf, String)> {
    let specimen = font_preview::probe_face(path, face)?;
    let source = font_preview::browser_source(path, &specimen, &user_data_folder())?;
    let font = file_url(&source)?;
    // GOTCHA: the face is part of the page filename (`font-<bg>-<face>.html`), like the backdrop:
    // another face must be another URL, not the old URL answered from cache with the previous
    // face's page.
    let page = user_data_folder().join(format!(
        "font-{}-{}.html",
        background.as_str(),
        specimen.face
    ));

    // `samples[0]` is the headline (the pangram when the font covers it; otherwise the font's own
    // fallback characters, `src/readers/font_preview/specimen.rs::sample_lines`) and the rest are
    // per-script lines. Every `<p>` gets `dir="auto"`, so Arabic/Hebrew lay out right-to-left
    // with punctuation on the correct side (`specimen_html`).
    let html = specimen_html(
        &font,
        version,
        background,
        &specimen.title,
        &specimen.samples,
    );

    write_page(&page, &html, version)
}

/// Specimen markup from a font URL, version, backdrop, title and sample lines; the URL goes
/// through `escape_attribute`, title and lines through `escape_text`.
///
/// Split from `font_page` for the reason `frame_html` is split from `frame_page`: the page file
/// `font-<bg>-<face>.html` is shared across fonts/hovers, so tests question pure markup rather
/// than a file another hover is writing.
pub(super) fn specimen_html(
    font: &str,
    version: u64,
    background: TransparentBackground,
    title: &str,
    samples: &[String],
) -> String {
    let lines: String = samples
        .iter()
        .enumerate()
        .map(|(index, line)| {
            let class = if index == 0 { "pangram" } else { "script" };
            format!(
                "<p class=\"line {class}\" dir=\"auto\">{}</p>",
                escape_text(line)
            )
        })
        .collect();

    // More lines than the box holds (`samples.len() > SPECIMEN_FULL_LINES`) are drawn smaller
    // (6vh/3.6vh, 1vh script margin) instead of overflowing; 8vh/5vh/1.6vh fit the usual pangram
    // plus a handful of script lines.
    let (pangram_size, script_size, script_margin) = if samples.len() > SPECIMEN_FULL_LINES {
        ("6vh", "3.6vh", "1vh")
    } else {
        ("8vh", "5vh", "1.6vh")
    };

    let (ink, shadow) = specimen_ink(background);
    format!(
        "{PAGE_HEAD}\
         body{{display:flex;flex-direction:column;justify-content:center;\
         padding:6vh 6vw;box-sizing:border-box;color:{ink};{shadow}}}\
         .title{{font-family:\"Segoe UI\",system-ui,sans-serif;font-size:2.4vh;\
         font-weight:600;opacity:.6;margin:0 0 2.4vh;white-space:nowrap;\
         overflow:hidden;text-overflow:ellipsis}}\
         .line{{font-family:\"RHPPreviewFont\",\"Segoe UI\",sans-serif;margin:0;\
         line-height:1.15}}\
         .pangram{{font-size:{pangram_size}}}\
         .script{{font-size:{script_size};margin-top:{script_margin}}}\
         </style>\
         <style>{no_interaction}</style>\
         <style>@font-face{{font-family:\"RHPPreviewFont\";\
         src:url(\"{font}?v={version}\")}}</style>\
         {checkerboard}\
         <div class=\"title\">{title}</div>{lines}",
        font = escape_attribute(font),
        title = escape_text(title),
        checkerboard = checkerboard_style(background),
        no_interaction = NO_INTERACTION_STYLE
    )
}

/// Line count `specimen_html` fits at the larger sizes (8vh pangram, 5vh scripts, 1.6vh margin):
/// the pangram plus six script lines. More than this — a pan-script font covering most of
/// `src/readers/font_preview/specimen.rs::SAMPLE_LINES` (10 entries) — switches to the smaller set.
const SPECIMEN_FULL_LINES: usize = 7;

/// Write `html` to `page` (creating the profile folder) and return `(page path, file:// URL with
/// ?v=<version>)` for `Host::navigate`; `None` if the folder/file write or
/// `src/engines/webview_preview/environment.rs::file_url` fails.
///
/// `version` is the document mtime in ms
/// (`src/engines/webview_preview/environment.rs::file_version`): it is in the page URL so the
/// browser does not serve a stale page after an edit, while the same version is cached.
fn write_page(page: &Path, html: &str, version: u64) -> Option<(PathBuf, String)> {
    std::fs::create_dir_all(user_data_folder()).ok()?;
    std::fs::write(page, html).ok()?;

    let url = format!("{}?v={version}", file_url(page)?);

    Some((page.to_path_buf(), url))
}

/// CSS painting the checkerboard backdrop (`#e0e0e0` base, `#909090` 32 px conic-gradient
/// squares), for the one backdrop the engine controller cannot be given: it accepts a single
/// colour only, so the page paints over the mid grey `(184,184,184)` from
/// `src/engines/webview_preview/environment.rs::background_color` (the average of the two square
/// colours). Empty for the other three backdrops, which the controller handles itself.
fn checkerboard_style(background: TransparentBackground) -> &'static str {
    const SQUARES: &str = "<style>html{background:#e0e0e0;background-image:\
         conic-gradient(#909090 25%,transparent 0 50%,#909090 0 75%,transparent 0);\
         background-size:32px 32px}</style>";

    match background {
        TransparentBackground::Checkerboard => SQUARES,
        _ => "",
    }
}

/// CSS refusing all pointer interaction for the two looked-at page kinds (`frame_html`,
/// `specimen_html`); never applied by `html_page`, the one running kind that keeps its pointer.
/// Rules: `pointer-events:none`, `user-select:none`, `-webkit-user-select:none`,
/// `-webkit-user-drag:none`.
///
/// WHY: a browser drag of an image is not a message this app sees. Chromium starts its own drag
/// session on the engine thread (image ghost following the pointer, modal loop holding the
/// pointer) at almost the same moment the pin starts its own window drag
/// (`src/ui/preview_window/pin_drag.rs::begin_pin_drag`); the release then reaches neither owner,
/// leaving the pin holding a capture nothing releases and the browser drag never ending. The two
/// halves of the refusal are `draggable="false"` on the `<img>` (`frame_html`) and
/// `pointer-events:none` removing the press that could start a drag; `user-select:none` stops a
/// specimen's text from being swept into one. WebView2 has no engine-level setting for either.
const NO_INTERACTION_STYLE: &str = "*{pointer-events:none;user-select:none;\
     -webkit-user-select:none;-webkit-user-drag:none}";

/// Ink `(color_css, shadow_css)` for a specimen per backdrop.
///
/// Black -> light `#f2f2f2`; White and Checkerboard -> dark `#1a1a1a` (the checkerboard's light
/// squares are `#e0e0e0`); Transparent -> light `#f2f2f2` with a soft dark `text-shadow`, since
/// there is no backdrop colour behind it to read against.
fn specimen_ink(background: TransparentBackground) -> (&'static str, &'static str) {
    match background {
        TransparentBackground::Black => ("#f2f2f2", ""),
        TransparentBackground::White | TransparentBackground::Checkerboard => ("#1a1a1a", ""),
        TransparentBackground::Transparent => ("#f2f2f2", "text-shadow:0 0 .45vh rgba(0,0,0,.6);"),
    }
}

/// Escape a `file://` URL for an HTML attribute value: `&` -> `&amp;`, `"` -> `&quot;`.
/// WHY: `src/paths.rs::file_url` percent-escapes only space, `#`, `?`, `%`; a raw `&` could be
/// read as a character reference and a raw `"` would close the attribute early.
pub(super) fn escape_attribute(url: &str) -> String {
    url.replace('&', "&amp;").replace('"', "&quot;")
}

/// Escape text for HTML content: `&` -> `&amp;`, `<` -> `&lt;`, `>` -> `&gt;`, `"` -> `&quot;`.
/// Applied to sample lines and to the specimen title, which comes from font-file tables.
fn escape_text(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

/// Ask the engine to draw `path` in `area` over `background`; returns immediately (the engine
/// thread navigates asynchronously, `api::showing_path` reports what landed).
///
/// Nothing is drawn by this app while waiting: the hover shows only its spinner.
/// `!api::draws(path)` calls `api::note_document_failed` (takes the spinner down) and writes no
/// want. Otherwise the want replaces `WANTED` and sends `Command::Show { generation }`; the engine
/// drops any show whose generation is no longer newest (`engine.rs::engine_thread`).
///
/// CONTRACT: the same `(path, background)` keeps its generation, so a pointer moving during
/// navigation updates only the box and does not supersede the navigation; a different path or
/// backdrop bumps `WANTED_GENERATION`.
/// ORDER: publish `WANTED` under its lock, then take `ENGINE`; re-check `shutting_down()` under
/// `ENGINE` (a shutdown latched while waiting wins, and no thread is started after it); send,
/// then `api::wake_engine_thread` so an in-flight navigation sees the new want at once.
/// GOTCHA: a dead engine thread (send error) is dropped from `ENGINE` so the next show starts a
/// fresh thread; the waiting hover is told either way (`note_document_failed`).
pub(crate) fn show(path: &Path, area: Area, background: TransparentBackground) {
    if shutting_down() {
        trace("show: the engine is shutting down");
        return;
    }

    if !draws(path) {
        trace(&format!(
            "show({}): not a document the engine draws",
            path.display()
        ));
        // The waiting hover is already on its spinner; `note_document_failed` sets
        // `api::FAILURE_NOTICE` so the preview loop ends that wait.
        note_document_failed();
        return;
    }

    let generation = {
        let Ok(mut wanted) = WANTED.lock() else {
            trace("show: the wanted cell is poisoned");
            note_document_failed();
            return;
        };

        let same_document = wanted
            .as_ref()
            .is_some_and(|wanted| wanted.path == path && wanted.background == background);

        let generation = if same_document {
            wanted.as_ref().map(|wanted| wanted.generation).unwrap_or(0)
        } else {
            WANTED_GENERATION.fetch_add(1, Ordering::AcqRel) + 1
        };

        *wanted = Some(Wanted {
            generation,
            path: path.to_path_buf(),
            background,
            area,
        });

        generation
    };

    let Ok(mut engine) = ENGINE.lock() else {
        trace("show: the engine's lock is poisoned");
        note_document_failed();
        return;
    };

    // Re-check under `ENGINE`: a shutdown latched while this call waited for the lock wins, so
    // no engine thread is started after it.
    if shutting_down() {
        trace("show: the engine is shutting down");
        return;
    }

    let sender = match engine.as_ref() {
        Some(engine) => engine.sender.clone(),
        None => match Engine::start() {
            Some(started) => {
                let sender = started.sender.clone();
                *engine = Some(started);
                sender
            }
            None => {
                trace("show: the engine refused to start while shutting down");
                return;
            }
        },
    };

    if let Err(error) = sender.send(Command::Show { generation }) {
        trace(&format!(
            "show({}): the engine's thread is gone: {error}",
            path.display()
        ));

        // A sender whose thread ended (e.g. a panic in a browser callback) would fail every later
        // show too. Drop the dead `Engine` so the next show starts a fresh thread, and end this
        // hover's wait (`note_document_failed`).
        *engine = None;

        note_document_failed();
        return;
    }

    // Wake the message pump: an in-flight navigation then sees the newer generation at once
    // (`api::wake_engine_thread`, `src/engines/webview_preview/host.rs::wait_for_navigation`).
    wake_engine_thread();
}

/// Take the engine window down while keeping the engine warm for the next document.
///
/// Clears `WANTED` and bumps `WANTED_GENERATION` (an in-flight navigation returns `Superseded`),
/// sends `Command::Hide` -> `Host::hide` (hide window, `publish(None)`, `drop_placement`,
/// `Host::suspend`), then wakes the engine pump. WHY warm: a cold start costs a browser start; a
/// warm navigation is milliseconds, and `Host::suspend` stops the hidden browser
/// (`src/engines/webview_preview/host.rs::Host::hide`).
///
/// CONTRACT: after this returns nothing is wanted; a navigation in flight is dropped, not shown.
pub(crate) fn hide() {
    if let Ok(mut wanted) = WANTED.lock() {
        *wanted = None;
    }
    WANTED_GENERATION.fetch_add(1, Ordering::AcqRel);

    let Ok(engine) = ENGINE.lock() else {
        return;
    };

    if let Some(engine) = engine.as_ref() {
        let _ = engine.sender.send(Command::Hide);
    }

    // No want remains: wake the pump so an in-flight navigation ends as `Superseded` instead of
    // waiting out `src/engines/webview_preview/host.rs::NAVIGATION_TIMEOUT`.
    wake_engine_thread();
}

/// Send `Command::Wake` to the kept engine thread so it re-reads its idle deadline after a
/// configuration change (engine TTL, away timer): the thread waits on a deadline, not a poll
/// (`engine.rs::engine_thread` -> `idle_time_left`). Caller:
/// `src/ui/preview_window/event_loop.rs::apply_config_reload_diff`.
///
/// Nothing is written down: the thread reads `CONFIG` itself when it looks.
pub(crate) fn wake() {
    let Ok(engine) = ENGINE.lock() else {
        return;
    };

    if let Some(engine) = engine.as_ref() {
        let _ = engine.sender.send(Command::Wake);
    }
}

/// Hide the engine window when either the wanted or the shown document is an HTML page: the
/// `Render HTML` row (or the `Text` kind) was just switched off (`api::renders_html`), and a page
/// left standing would stay up until the pointer leaves.
///
/// Checks both `api::wanted` and `api::showing_path` (`text_formats::is_html_extension`): a switch
/// flipped while the engine is still navigating has no shown page yet, and the landing page would
/// otherwise remain. Caller: `src/ui/preview_window/requests.rs::hide_html_page`, which returns
/// early while `pinned()` (pins end via `RefreshTypes` instead).
pub(crate) fn hide_html_preview() {
    let watching_html = wanted().is_some_and(|want| text_formats::is_html_extension(&want.path));
    let showing_html = showing_path().is_some_and(|path| text_formats::is_html_extension(&path));

    if watching_html || showing_html {
        hide();
    }
}

/// Move an existing want for `path` to `area` in place (no `Command` sent): what a pointer still
/// moving during navigation asks for, since `Host::show` places the window at
/// `api::wanted_area(generation)` when the page arrives.
///
/// CONTRACT: no-op unless `WANTED.path == path`; a want for another file is replaced by `show`,
/// not modified here. Generation and `WANTED.background` are untouched (box-only update).
pub(crate) fn wanted_here(path: &Path, area: Area) {
    if let Ok(mut wanted) = WANTED.lock() {
        if let Some(wanted) = wanted.as_mut().filter(|wanted| wanted.path == path) {
            wanted.area = area;
        }
    }
}

/// Move the engine window (or the pending want) to a new box for a preview whose own window
/// changed: pin drag, resize, maximize, restore, display move. Caller:
/// `src/ui/preview_window/pin_install.rs` (`MediaType::EngineSvg | EngineFont` box change).
///
/// Dispatches on `box_change(owed, holds, same_box)`. `BoxChange::Want` (owed, not held):
/// `wanted_here` only, no command — the page lands at the newest want box (`Host::show` ->
/// `wanted_area`). `BoxChange::Window` (owed and held): `wanted_here` + `ask_place` — a
/// placement moves the window without a `show` (`Host::place`), unless the backdrop changed and
/// `engine.rs::carry_out_placement` rewrites the page via `Host::show` (`Host::needs_page`).
/// `BoxChange::Nothing`: box unchanged or file neither held nor owed.
///
/// GOTCHA: `same_box` compares `WANTED.path` and `area` only, not `background`, so a backdrop
/// change at the same box is `BoxChange::Nothing` here. A drag is many of these, so this check
/// short-circuits.
pub(crate) fn place(path: &Path, area: Area, background: TransparentBackground) {
    // Inputs read from `api`: `owed(path)` (`WANTED.path == path` and not in failure standdown),
    // `holds` (`api::showing_path() == Some(path)`, i.e. `SHOWN`), `same_box` (`WANTED.path` and
    // `WANTED.area` match, background ignored). A drag is many of these, so `same_box` keeps a
    // stationary box from asking anything.
    let owed = owed(path);
    let holds = showing_path().is_some_and(|shown| shown == path);
    let same_box = WANTED
        .lock()
        .ok()
        .and_then(|wanted| {
            wanted
                .as_ref()
                .map(|wanted| wanted.path == path && wanted.area == area)
        })
        .unwrap_or(false);

    match box_change(owed, holds, same_box) {
        // Pending document: only the want moves; no command. `Host::show` places the window at
        // `wanted_area(generation)` on arrival, so a box that changed while the browser came up is
        // still honoured (see `wanted_here`).
        BoxChange::Want => wanted_here(path, area),
        // Held document: its window has to move with the box, so the want is moved too (a later
        // navigation lands in the current box) and a placement moves the window without a `show`
        // (see `ask_place`, `Host::place`; backdrop change -> `Host::needs_page` -> `Host::show`).
        BoxChange::Window => {
            wanted_here(path, area);
            ask_place(path, area, background);
        }
        // Box unchanged, or a file neither held nor owed: nothing to move and nothing asked (see
        // `box_change`).
        BoxChange::Nothing => {}
    }
}

/// Re-ask for the pinned engine page's placement even when its box did not change: what a pinned
/// page owes when the pin was raised over the window covering it (caller:
/// `src/ui/preview_window/pin_lifecycle.rs::place_pinned_siblings`).
///
/// Always calls `wanted_here` + `ask_place`, unlike `place` which short-circuits on an unchanged
/// box. `engine.rs::carry_out_placement` then drops the ask if the host does not hold `path`
/// (document still navigating; the want keeps the new box), rewrites the page via `Host::show`
/// if the backdrop changed (`Host::needs_page`), or moves the window via `Host::place` without
/// waking the browser otherwise.
pub(crate) fn raise(path: &Path, area: Area, background: TransparentBackground) {
    wanted_here(path, area);
    ask_place(path, area, background);
}

/// Publish `(path, background, area)` into `PLACED` and ensure at most one `Command::Place` is
/// outstanding via `PLACE_ASKED`.
///
/// Coalescing: every call overwrites the single `PLACED` cell, so a drag's newest box is what the
/// engine eventually moves to; if `PLACE_ASKED` was already true, the command is skipped and the
/// queued ask takes the newer cell (`api::take_placement` clears the flag before reading).
///
/// CONTRACT: when no engine is present, its lock is poisoned or the send fails, `PLACE_ASKED` is
/// reset to false so later placements are not frozen (a stuck flag stops the window following the
/// hand for the rest of the run); the `PLACED` cell still holds the box.
pub(super) fn ask_place(path: &Path, area: Area, background: TransparentBackground) {
    if let Ok(mut placed) = PLACED.lock() {
        *placed = Some(Placement {
            path: path.to_path_buf(),
            background,
            area,
        });
    } else {
        return;
    }

    // One outstanding placement at a time: the newest box rides in `PLACED`, not in the command,
    // so any drag length costs one `Command::Place` in flight.
    if PLACE_ASKED.swap(true, Ordering::AcqRel) {
        return;
    }

    let Ok(engine) = ENGINE.lock() else {
        PLACE_ASKED.store(false, Ordering::Release);
        return;
    };

    match engine.as_ref() {
        Some(engine) if engine.sender.send(Command::Place).is_ok() => {}
        _ => PLACE_ASKED.store(false, Ordering::Release),
    }
}

/// What `pages::place` should do for a box that changed under a document.
///
/// WHY `holds` is needed beyond `owed`: a landed document keeps its want until another file
/// replaces it, so `owed` alone cannot tell "still navigating" from "held on screen"; treating a
/// held document as pending moved nothing and left a dragged pinned window's page behind. The
/// window (`api::showing_path` / `SHOWN`, passed as `holds`) separates the two.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum BoxChange {
    /// No-op: box unchanged (`same_box`), or file neither owed nor held.
    Nothing,
    /// Box only: update the pending want (`wanted_here`), send no command (document not landed).
    Want,
    /// Held window: `wanted_here` + `ask_place`; no re-navigation unless the backdrop changed.
    Window,
}

/// Map `(owed, holds, same_box)` to a `BoxChange` arm; see `place` and `BoxChange` for inputs.
pub(super) fn box_change(owed: bool, holds: bool, same_box: bool) -> BoxChange {
    if same_box {
        return BoxChange::Nothing;
    }

    if owed {
        // `owed` already gates this branch: `holds` adds that the shown window is this path
        // (`SHOWN == path`), not a document nobody wants any more.
        return if holds {
            BoxChange::Window
        } else {
            BoxChange::Want
        };
    }

    BoxChange::Nothing
}

/// Test-only: publish a `WANTED` entry for `path` with no engine behind it and bump
/// `WANTED_GENERATION`, so `api::owed`/`api::is_behind` answer as while a browser is starting
/// without starting one. Caller: `src/ui/preview_window/tests/pin_frames.rs` (a pin whose engine
/// is coming up is alive).
///
/// Uses `TransparentBackground::Black` and an 8x8 box at (0,0); pair with `clear_want_for_test`.
#[cfg(test)]
pub(crate) fn publish_want_for_test(path: &Path) {
    let generation = WANTED_GENERATION.fetch_add(1, Ordering::AcqRel) + 1;

    if let Ok(mut wanted) = WANTED.lock() {
        *wanted = Some(Wanted {
            generation,
            path: path.to_path_buf(),
            background: TransparentBackground::Black,
            area: Area {
                x: 0,
                y: 0,
                width: 8,
                height: 8,
            },
        });
    }
}

/// Test-only: clear `WANTED` and bump `WANTED_GENERATION`, undoing `publish_want_for_test`.
#[cfg(test)]
pub(crate) fn clear_want_for_test() {
    if let Ok(mut wanted) = WANTED.lock() {
        *wanted = None;
    }

    WANTED_GENERATION.fetch_add(1, Ordering::AcqRel);
}

/// Tear down the kept engine (browser, window, thread) and leave nothing owed behind; shared by
/// `shutdown` (app exit) and `release` (resume from sleep).
///
/// ORDER: clear `WANTED` and bump `WANTED_GENERATION` first, so an in-flight
/// `src/engines/webview_preview/host.rs::wait_for_navigation` sees `!is_wanted(generation)` and
/// returns `Superseded` at once (`wait_for_suspend` is not generation-checked; it only waits out
/// `SUSPEND_TIMEOUT`, 250 ms); then `api::drop_placement`; then take `ENGINE`, send
/// `Command::Shutdown`, wake the pump (`api::wake_engine_thread`) and `thread.join()`.
fn close_the_engine() {
    if let Ok(mut wanted) = WANTED.lock() {
        *wanted = None;
    }
    WANTED_GENERATION.fetch_add(1, Ordering::AcqRel);

    // A placement for a window about to be destroyed belongs to nothing; the joined thread will
    // not take it, and the next engine must start with none owed (`api::drop_placement` clears
    // `PLACED` and `PLACE_ASKED`).
    drop_placement();

    let engine = ENGINE.lock().ok().and_then(|mut engine| engine.take());

    if let Some(engine) = engine {
        let _ = engine.sender.send(Command::Shutdown);
        wake_engine_thread();
        let _ = engine.thread.join();
    }
}

/// Final engine shutdown for app exit: latch (`engine.rs::begin_shutting_down`, so a late
/// `show`/`Engine::start` cannot begin a browser behind it), `close_the_engine`, end this
/// process's browser children (`engine_processes::end_our_browsers`) and remove its profile
/// folders (`environment::remove_profile_for_pid(std::process::id())`).
///
/// `end_our_browsers` ends every `BROWSER_IMAGE` process whose parent is this process plus
/// descendants: the engine thread closes its own browser on the way out, but a browser that
/// outlived it — or one never recorded because it could not be told apart from an earlier
/// engine's — is only reachable by parent pid; another app's browser is not this process's child.
/// `remove_profile_for_pid` removes `<pid>` and `<pid>-pin*` under `profile_root()` (locked
/// folders ignored; the next start's sweep catches them).
pub(crate) fn shutdown() {
    begin_shutting_down();
    close_the_engine();

    // The engine thread ends its own browser on exit; this catches any `BROWSER_IMAGE` child of
    // this process left behind (e.g. an unrecorded browser) without touching another app's.
    engine_processes::end_our_browsers();
    super::environment::remove_profile_for_pid(std::process::id());
}

/// Resume-from-sleep teardown: close the kept engine and end this process's browsers without
/// latching shutdown, so the next SVG/font/HTML hover starts a fresh thread and browser.
///
/// Called from `src/ui/preview_window/event_loop.rs`'s `RESUME_FROM_SLEEP` branch (flag set by
/// the `WM_POWERBROADCAST` handler in `src/ui/preview_window/window_proc.rs`): a browser does not
/// survive suspend in any useful state, but a `shutdown` latch would leave every later hover
/// waiting on a spinner (`engine.rs::SHUTTING_DOWN`).
pub(crate) fn release() {
    close_the_engine();
    engine_processes::end_our_browsers();
}

#[cfg(test)]
mod shutdown_latch_tests {
    use super::*;

    /// Once shutdown has begun (`engine.rs::begin_shutting_down`), a late `show` writes no want
    /// and starts no engine thread, and `Engine::start` returns `None`.
    #[test]
    fn a_shutdown_latch_stops_a_late_show_and_engine_start() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        super::super::clear_want_for_test();
        super::super::engine::begin_shutting_down();

        assert!(
            super::super::engine::Engine::start().is_none(),
            "no engine thread is spawned after shutdown begins"
        );

        let path = std::env::temp_dir().join("rhp-shutdown-latch.svg");
        show(
            &path,
            Area {
                x: 0,
                y: 0,
                width: 64,
                height: 64,
            },
            TransparentBackground::Black,
        );

        assert!(
            ENGINE.lock().ok().is_some_and(|engine| engine.is_none()),
            "a late show does not make an engine after shutdown begins"
        );
        assert!(
            wanted().is_none(),
            "and writes no want for an engine nothing will draw"
        );

        super::super::engine::reset_shutdown_latch_for_test();
        assert!(!shutting_down());
    }

    /// `release` does not set `engine.rs::SHUTTING_DOWN`: the kept engine is dropped and a fresh
    /// `Engine::start` succeeds for the next rendered HTML/SVG/font hover.
    #[test]
    fn a_release_does_not_latch_the_engine_shut_for_the_rest_of_the_run() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        super::super::clear_want_for_test();
        super::super::engine::reset_shutdown_latch_for_test();

        release();

        assert!(
            !shutting_down(),
            "a resume release leaves the engine able to begin another browser"
        );
        assert!(
            ENGINE.lock().ok().is_some_and(|engine| engine.is_none()),
            "the kept engine is let go"
        );

        let started = super::super::engine::Engine::start()
            .expect("a fresh engine thread can be begun after a resume release");
        let _ = started.sender.send(Command::Shutdown);
        let _ = started.thread.join();
    }
}
