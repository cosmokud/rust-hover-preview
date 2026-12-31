//! Engine-render routing and requests: which external engine is owed a file, the kind and
//! backdrop a WebView-drawn file is shown under, kind-gated list checks, and the polled
//! answer for engines that write a page into the document cache.

use super::*;
use crate::formats::content_type::{Content, Probe};

/// Backdrop for `backdrop`, read from `CONFIG` under one lock.
///
/// CONTRACT: poisoned `CONFIG` -> per-variant `DEFAULT_*_BACKGROUND`.
/// XREF: `src/formats/routing.rs::{Backdrop, backdrop_of, backdrop_value}`; `backdrop_of`
/// never returns `Dds` (`src/ui/preview_window/pin_model.rs::preview_background` maps
/// `MediaType::Dds` to it).
pub(super) fn current_background(
    backdrop: crate::formats::routing::Backdrop,
) -> TransparentBackground {
    CONFIG
        .lock()
        .map(|cfg| crate::formats::routing::backdrop_value(backdrop, &cfg))
        .unwrap_or(match backdrop {
            crate::formats::routing::Backdrop::Image => DEFAULT_IMAGE_BACKGROUND,
            crate::formats::routing::Backdrop::Font => DEFAULT_FONT_BACKGROUND,
            crate::formats::routing::Backdrop::Dds => DEFAULT_DDS_BACKGROUND,
            crate::formats::routing::Backdrop::Design => DEFAULT_DESIGN_BACKGROUND,
            crate::formats::routing::Backdrop::Vector => DEFAULT_VECTOR_BACKGROUND,
            crate::formats::routing::Backdrop::Html => DEFAULT_HTML_BACKGROUND,
        })
}

/// Browser-drawn page kind of `path` by name: `svg`/`svgz` -> `Svg`, `[font]` name ->
/// `FontSpecimen`, HTML extension -> `Html`, else `None`.
///
/// ORDER: SVG, font list, HTML extension (first match wins). Locks `CONFIG` via `named_as`.
/// Caller: `engine_background`; `HoverFacts::html_drawn_by_the_engine` is the route-carrying
/// form for a hover already read.
/// XREF: `src/readers/svg_preview.rs::is_svg_file`,
/// `src/formats/text_formats.rs::is_html_extension`, `src/formats/routing.rs::WebPage`.
pub(super) fn web_page_of(path: &Path) -> Option<crate::formats::routing::WebPage> {
    use crate::formats::routing::WebPage;

    if svg_preview::is_svg_file(path) {
        Some(WebPage::Svg)
    } else if named_as(path, PreviewType::Fonts) {
        Some(WebPage::FontSpecimen)
    } else if crate::formats::text_formats::is_html_extension(path) {
        Some(WebPage::Html)
    } else {
        None
    }
}

/// Backdrop for an engine-drawn (WebView) preview of `path`.
///
/// CONTRACT: `routing::backdrop_of(PreviewType::Vector, web_page_of(path))`; `web` overrides
/// `Vector` per page (`FontSpecimen` -> `Font`, `Html` -> `Html`, `Svg` -> `Vector`).
/// GOTCHA: HTML's kind is `Text` and an `svg` in a hand-edited `[image]` is `Images`; the `web`
/// arm is what keeps both off `Backdrop::Image` (see `src/formats/routing.rs::backdrop_of`).
pub(super) fn engine_background(path: &Path) -> TransparentBackground {
    current_background(crate::formats::routing::backdrop_of(
        PreviewType::Vector,
        web_page_of(path),
    ))
}

/// Preview kind of the WebView engine window `path` would be shown in, or `None` when no
/// engine window is the preview.
///
/// CONTRACT: `Vector` (SVG), `Fonts` (specimen), or `Text` (HTML; the engine preview is the
/// text kind's) only while `webview_preview::draws(path)` holds (runtime installed/not in
/// standdown; SVG/font name list; HTML also needs `render_html` via `page_runs`).
/// ORDER: `Content::Kind(_)` uses `HoverFacts::routed_kind` (bytes outrank name): `Vector`
/// needs `svg_document()` (svg/svgz name) and `draws`; `Fonts` needs `draws` (its `[font]`
/// name list); `Text` needs `html_drawn_by_the_engine()`. `Content::Unknown` maps
/// `route.drawn_by == WebView(web)` when `draws`; `Content::Foreign` -> `None`.
/// GOTCHA: `draws` is name-gated: a font named `.docx` (bytes `Kind(Fonts)`) fails
/// `font_formats::is_font_file` -> `None` (the loader also probes with `font_preview::probe`
/// before `draws`; `load_dispatch.rs::load_media_of_kind`). A non-svg drawing name (metafile/EPS,
/// or SVG bytes under a non-svg name) has `svg_document()` false (name-only) -> `None`: the
/// drawing layer replays it, not the engine.
/// Callers: loop replay/take-down/pin-settle (`event_loop.rs`), `pinned_engine_media`,
/// `pin_install.rs`, `pin_lifecycle.rs`.
/// XREF: `src/formats/routing.rs::drawn_by_of`, `src/engines/webview_preview/api.rs::draws`.
pub(super) fn engine_kind_of(path: &Path) -> Option<PreviewType> {
    let hover = HoverFacts::read(path);

    match hover.route.content {
        // Bytes name a kind: only the three WebView kinds qualify, and each guard re-checks
        // the name-side half (`draws`/`svg_document`/`html_drawn_by_the_engine`).
        crate::formats::content_type::Content::Kind(_) => match hover.routed_kind() {
            Some(PreviewType::Vector) if hover.svg_document() && webview_preview::draws(path) => {
                Some(PreviewType::Vector)
            }
            Some(PreviewType::Fonts) if webview_preview::draws(path) => Some(PreviewType::Fonts),
            // HTML is the `Text` kind; its gate is the text preview's and the loader reaches
            // the engine through the same arm (`load_dispatch.rs::load_media_of_kind`).
            Some(PreviewType::Text) if hover.html_drawn_by_the_engine() => Some(PreviewType::Text),
            _ => None,
        },

        // Bytes name nothing: the name's `drawn_by` picks `WebView(web)` (`drawn_by_of`);
        // `draws` still gates on machine and `render_html` (with `render_html` off an HTML
        // file is the app's text preview, not the engine's).
        crate::formats::content_type::Content::Unknown => match hover.route.drawn_by {
            crate::formats::routing::DrawnBy::WebView(web) if webview_preview::draws(path) => {
                match web {
                    crate::formats::routing::WebPage::Svg => Some(PreviewType::Vector),
                    crate::formats::routing::WebPage::FontSpecimen => Some(PreviewType::Fonts),
                    crate::formats::routing::WebPage::Html => Some(PreviewType::Text),
                }
            }
            _ => None,
        },

        // No kind previews a foreign format, so no engine window either.
        crate::formats::content_type::Content::Foreign => None,
    }
}

/// Whether `path` is an HTML page the WebView engine draws: `htm`/`html` name AND
/// `webview_preview::draws(path)` (runtime able to draw AND `render_html` on via `page_runs`).
/// XREF: `src/formats/text_formats.rs::is_html_extension`,
/// `src/engines/webview_preview/api.rs::draws`; `HoverFacts::html_drawn_by_the_engine` is the
/// route-carrying form for a hover already read.
pub(super) fn html_is_engine_drawn(path: &Path) -> bool {
    crate::formats::text_formats::is_html_extension(path) && webview_preview::draws(path)
}

/// Whether `path` may be previewed as `kind`: `kind`'s list row claims it AND its tray gate is
/// on (`routing::previewed_as`), under one `CONFIG` lock; `false` on poisoned lock.
///
/// INVARIANT: `Videos` must not be asked here (debug_assert): its `ts`/`mts` probe opens the
/// file (`video_formats::matches_any_video_list`) while this holds `CONFIG`. Ask
/// `HoverFacts::is_video` instead. Excludes are checked inside `routing::named_as`.
/// XREF: `src/formats/routing.rs::previewed_as`,
/// `src/config/config/setting_types.rs::enabled_in`.
pub(super) fn previewed_as(path: &Path, kind: PreviewType) -> bool {
    debug_assert_ne!(
        kind,
        PreviewType::Videos,
        "asked under a lock, and this kind reads the file"
    );

    CONFIG
        .lock()
        .map(|config| crate::formats::routing::previewed_as(path, &config, kind))
        .unwrap_or(false)
}

/// Whether `kind`'s list row claims `path` (excludes checked), ignoring the tray gate.
///
/// CONTRACT: same list question as `previewed_as` without `enabled_in`; `false` on poisoned
/// lock. GOTCHA: `Videos` opens `ts`/`mts` under this lock (do not ask it here).
/// Callers: `web_page_of`,
/// `src/ui/preview_window/hover_film_host.rs::the_hover_film_is_kept_in_a_host` (Models), tests.
pub(super) fn named_as(path: &Path, kind: PreviewType) -> bool {
    CONFIG
        .lock()
        .map(|config| crate::formats::routing::named_as(path, &config, kind))
        .unwrap_or(false)
}

/// Ceiling (frames/s) for the pinned-animation FPS slider (`PinFps`), sanitized:
/// `1..=960` (`sanitize_animated_fps_max`); `DEFAULT_ANIMATED_FPS_MAX` (180) on poisoned
/// `CONFIG`. XREF: `src/config/config/app_config.rs::AppConfig::animated_fps_max`.
pub(super) fn current_animated_fps_max() -> u32 {
    CONFIG
        .lock()
        .map(|cfg| sanitize_animated_fps_max(cfg.animated_fps_max))
        .unwrap_or(DEFAULT_ANIMATED_FPS_MAX)
}

/// Playback cap (frames/s) for animated WebP, sanitized (`0` -> `DEFAULT_WEBP_PLAYBACK_FPS` 90,
/// else clamped `1..=90`); default on poisoned `CONFIG`. Used as a floor on frame delay in
/// `src/ui/preview_window/media_types.rs::effective_frame_delay_ms`.
pub(super) fn current_webp_playback_fps() -> u32 {
    CONFIG
        .lock()
        .map(|cfg| sanitize_webp_playback_fps(cfg.webp_playback_fps))
        .unwrap_or(DEFAULT_WEBP_PLAYBACK_FPS)
}

/// Whether the Office render tier (MicrosoftOffice automation) owes `path`'s page now.
///
/// CONTRACT: `previewed_as(Document)` AND `office_render::enabled()` (both the
/// `document_preview_enabled` gate) AND `office_formats::page_engine(path) ==
/// Some(OfficeEngine::MicrosoftOffice)` AND not `content_names_another_kind(path, Document)`
/// (bytes outrank name), AND either no held page (`office_render::held_page` None) or
/// `office_render::page_is_narrower_than(path, &page, width)` (true only for a PowerPoint PNG
/// export narrower than the width this room needs; workbook pictures and PDFs never re-render).
pub(super) fn office_render_is_due(path: &Path, width: u32) -> bool {
    if !previewed_as(path, PreviewType::Document) || !office_render::enabled() {
        return false;
    }

    // Bytes outrank the name: a picture under a `.docx` name is not Office's to render
    // (`content_names_another_kind`; see `src/formats/content_type`).
    if content_names_another_kind(path, PreviewType::Document) {
        return false;
    }

    // Only the MicrosoftOffice tier renders here; when `page_engine` picks a render engine
    // (LibreOffice/CLI) or the family app is absent and falls to LibreOffice,
    // `libre_render_is_due` owns the file (`src/formats/office_formats.rs::page_engine`).
    if office_formats::page_engine(path) != Some(OfficeEngine::MicrosoftOffice) {
        return false;
    }

    match office_render::held_page(path) {
        Some(page) => office_render::page_is_narrower_than(path, &page, width),
        None => true,
    }
}

/// Ask the Office render tier for `path`'s page if `office_render_is_due`, returning the
/// `(path, generation)` wait the loop tracks; `None` otherwise.
///
/// WHY: the page does not exist until Office exports it; `office_render::request` queues on the
/// worker thread (newest wins) and returns immediately. Called when the hover is installed
/// (`src/ui/preview_window/event_loop.rs`), so the render starts before the spinner delay runs
/// out and the worker stays warm for later documents.
/// CONTRACT: `width`/`height` are the render room (display room, not the spinner box).
/// Completion arrives by `notify_office_render`, not through this return.
pub(super) fn request_office_render(
    path: &Path,
    generation: u64,
    width: u32,
    height: u32,
) -> Option<(PathBuf, u64)> {
    if !office_render_is_due(path, width) {
        return None;
    }

    office_render::request(path, width, height, generation);
    Some((path.to_path_buf(), generation))
}

/// Probe-reusing form of `content_names_another_kind`
/// (`src/ui/preview_window/hover_facts.rs`): whether the bytes `probe` read name a previewable kind
/// *other* than `kind` (`Content::Kind(named) if named != kind`); agreement, `Foreign` and
/// `Unknown` are `false`. Classifies through `content_type::answer` on the already-read probe, so
/// no second `Probe::read`/`HoverFacts::read` is spent.
/// GOTCHA: `HoverFacts::read` already asked `answer` for this file version in `routing::resolve`, so
/// this is an `ANSWERS` cache hit. Under a poisoned `CONFIG` this answers `false`
/// (`Content::Unknown`) where `HoverFacts::read` would resolve against `AppConfig::default()`.
/// Caller: layout `src/ui/preview_window/dimensions.rs::page_is_on_the_way_with` (Document
/// bytes-outrank-name guard).
pub(super) fn content_names_another_kind_of(probe: &Probe, kind: PreviewType) -> bool {
    matches!(content_of_probe(probe), Content::Kind(named) if named != kind)
}

/// Classify an already-read `probe` under one `CONFIG` snapshot clone: the guard is dropped
/// before `content_type::answer` runs (`src/formats/content_type/probe.rs::of_reaching_config`
/// has the same ORDER), and a poisoned lock answers `Content::Unknown` (no lists consulted).
/// No `Probe::read` here; shared by `content_names_another_kind_of` and the
/// `*_render_is_due_with_probe` helpers generally via each format's own probe form.
fn content_of_probe(probe: &Probe) -> Content {
    let Ok(config) = CONFIG.lock().map(|config| config.clone()) else {
        return Content::Unknown;
    };

    crate::formats::content_type::answer(probe, &config)
}

/// Whether the external render engine (LibreOffice or a CLI engine) owes `path`'s page now.
///
/// ORDER: `libre_formats::engine_page_kind` (`Some(Libre)` for `[libre]` names/content;
/// `Some(Document)` for an Office file whose `office_formats::page_engine` is a render engine,
/// not `MicrosoftOffice`) -> that `PreviewType` enabled (`PreviewType::enabled`; both share
/// `document_preview_enabled`) -> `external_engine_for_kind` -> installed
/// (`external_engine_available`) -> `external_page_status(path, engine, kind == Document)` is
/// `Some((false, false))` (no drawn page and not refused; `office == true` validates through
/// `office_preview::engine_page_for` and forgets an unreadable page).
/// The kind (`Libre` or `Document`) is part of the answer: it drives the preview scale
/// (`src/ui/preview_window/preview_scale.rs`; `src/formats/libre_formats.rs::engine_page_kind`).
/// Callers: layout `src/ui/preview_window/dimensions.rs::page_is_on_the_way`,
/// `src/ui/preview_window/load_dispatch.rs` (`awaiting_render`), loop via
/// `request_libre_render`. Probe-reusing form (zero extra `Probe::read`):
/// `libre_render_is_due_with_probe`.
pub(super) fn libre_render_is_due(path: &Path) -> bool {
    libre_render_is_due_for(path, libre_formats::engine_page_kind(path))
}

/// Probe-reusing form of `libre_render_is_due`: the page kind comes from
/// `libre_formats::engine_page_kind_with_probe(probe)` (no `Probe::read`), the rest of the
/// chain is `libre_render_is_due_for`'s.
/// Caller: `src/ui/preview_window/dimensions.rs::page_is_on_the_way_with` (the hover's single
/// probe, `HoverFacts::probe`).
pub(super) fn libre_render_is_due_with_probe(probe: &Probe) -> bool {
    libre_render_is_due_for(
        probe.path(),
        libre_formats::engine_page_kind_with_probe(probe),
    )
}

/// Shared body of the two `libre_render_is_due*` forms with the engine page kind in hand.
fn libre_render_is_due_for(path: &Path, kind: Option<PreviewType>) -> bool {
    if !kind.is_some_and(PreviewType::enabled) {
        return false;
    }

    let Some(engine) = external_engine_for_kind(path, kind) else {
        return false;
    };

    external_engine_available(engine)
        && matches!(
            external_page_status(path, engine, kind == Some(PreviewType::Document)),
            Some((false, false))
        )
}

/// `(engine, kind)` for the external render page of `path`; `None` when no external renderer
/// owns it (`office_formats::page_engine` is `MicrosoftOffice`/absent and kind is not
/// `Some(Libre)`). `kind` comes from `libre_formats::engine_page_kind`.
/// XREF: `src/formats/office_formats.rs::page_engine` is the single engine choice shared with
/// the loader.
fn external_engine_for(path: &Path) -> Option<(OfficeEngine, Option<PreviewType>)> {
    let kind = libre_formats::engine_page_kind(path);

    external_engine_for_kind(path, kind).map(|engine| (engine, kind))
}

/// External renderer for `path` given `kind` already asked (`libre_formats::engine_page_kind`).
///
/// ORDER: `page_engine(path)` CLI engine (`OfficeEngine::is_cli`: OnlyOffice, WordCraft,
/// GridCraft, DeckCraft) -> it; `Some(LibreOffice)` -> LibreOffice; else
/// `kind == Some(Libre)` -> LibreOffice (even if `page_engine` is `MicrosoftOffice`/`None`);
/// else `None` (`MicrosoftOffice` is the Office automation tier, not an external renderer).
fn external_engine_for_kind(path: &Path, kind: Option<PreviewType>) -> Option<OfficeEngine> {
    match office_formats::page_engine(path) {
        Some(engine) if engine.is_cli() => Some(engine),
        Some(OfficeEngine::LibreOffice) => Some(OfficeEngine::LibreOffice),
        _ if matches!(kind, Some(PreviewType::Libre)) => Some(OfficeEngine::LibreOffice),
        _ => None,
    }
}

/// Whether LibreOffice is the renderer chosen for `path`'s page (`external_engine_for` ==
/// `Some((OfficeEngine::LibreOffice, _))`).
/// Caller: `src/engines/libreoffice_render.rs::local_preview_uses_libreoffice` via
/// `src/ui/preview_window/requests.rs::a_local_preview_shows`, to spare a kept-warm engine
/// while a local hover/pin shows one of its documents.
pub(crate) fn libreoffice_draws(path: &Path) -> bool {
    matches!(
        external_engine_for(path),
        Some((OfficeEngine::LibreOffice, _))
    )
}

/// Whether the external renderer `engine` is installed; `false` for non-CLI, non-LibreOffice
/// engines (`MicrosoftOffice`, `ArtCraft`). Locks `CONFIG` through `available()`.
fn external_engine_available(engine: OfficeEngine) -> bool {
    match engine {
        OfficeEngine::LibreOffice => libreoffice_render::available(),
        engine if engine.is_cli() => cli_office_render::available(engine),
        _ => false,
    }
}

/// `(drawn, refused)` for the external renderer `engine` on `path`, or `None` when `engine` is
/// neither LibreOffice nor a CLI engine.
///
/// `office` true (`PreviewType::Document`): `drawn` is `office_preview::engine_page_for`,
/// which validates the page and forgets an unreadable one (`document_cache::forget`) so the
/// engine redraws instead of the hover waiting on a corrupt page forever. `office` false
/// (`[libre]`): `rendered_page(path)` of the engine. Both `rendered_page` arms check `usable`
/// (`%PDF-`). `refused`: `libreoffice_render::refused` / `cli_office_render::refused` (false
/// when a usable page exists).
fn external_page_status(path: &Path, engine: OfficeEngine, office: bool) -> Option<(bool, bool)> {
    let refused = match engine {
        OfficeEngine::LibreOffice => libreoffice_render::refused(path),
        engine if engine.is_cli() => cli_office_render::refused(path, engine),
        _ => return None,
    };

    let drawn = if office {
        office_preview::engine_page_for(path, engine).is_some()
    } else {
        match engine {
            OfficeEngine::LibreOffice => libreoffice_render::rendered_page(path).is_some(),
            engine if engine.is_cli() => cli_office_render::rendered_page(path, engine).is_some(),
            _ => false,
        }
    };

    Some((drawn, refused))
}

/// Ask the external renderer for `path`'s page when `libre_render_is_due`, returning the
/// `(path, generation)` wait; `None` otherwise.
/// ORDER: `external_engine_for(path)` -> `libre_render_is_due` -> `libreoffice_render::request`
/// or `cli_office_render::request` (queues on the engine worker thread, returns at once).
/// The loop polls `engine_page_answer` for the page or refusal.
pub(super) fn request_libre_render(path: &Path, generation: u64) -> Option<(PathBuf, u64)> {
    let (engine, _) = external_engine_for(path)?;

    if !libre_render_is_due(path) {
        return None;
    }

    match engine {
        OfficeEngine::LibreOffice => libreoffice_render::request(path),
        engine if engine.is_cli() => cli_office_render::request(path, engine),
        _ => return None,
    }

    Some((path.to_path_buf(), generation))
}

/// Whether ImageMagick is owed a picture of `path` now.
///
/// CONTRACT: `magick_formats::is_the_only_reader(path)` (engine-only names: bytes `Kind(Magick)`
/// or unknown name in `[magick]`) OR (`measured_as_nothing(path)` OR
/// `magick_formats::codec_frame_is_a_thumbnail(path)`) AND `magick_fallback_is_due(path)`.
/// `measured_as_nothing`: layout's held measure for this version is `Some(None)` (the app's
/// readers answered nothing); a picture with a measured box is not due (`held_box`, `picture_box`).
/// Callers: layout `src/ui/preview_window/dimensions.rs::page_is_on_the_way`, loader
/// `src/ui/preview_window/load_dispatch.rs::load_media_of_kind` (Images fallback holds the raw
/// preview while the engine is owed), `request_magick_render`, tests. Probe-reusing form (zero
/// extra `Probe::read`, fallback arm included): `magick_render_is_due_with_probe`.
pub(super) fn magick_render_is_due(path: &Path) -> bool {
    magick_render_is_due_for(path, magick_formats::is_the_only_reader(path))
}

/// Probe-reusing form of `magick_render_is_due`: the only-reader and engine-picture
/// classifications come from `magick_formats::{is_the_only_reader,is_engine_picture}_with_probe`
/// on the caller's probe, so neither arm spends a `Probe::read`.
/// Caller: `src/ui/preview_window/dimensions.rs::page_is_on_the_way_with`.
pub(super) fn magick_render_is_due_with_probe(probe: &Probe) -> bool {
    let path = probe.path();

    if magick_formats::is_the_only_reader_with_probe(probe) {
        return true;
    }

    (measured_as_nothing(path)
        // A WIC thumbnail frame is not a full answer for a raw; converter is owed it
        // (`magick_formats::codec_frame_is_a_thumbnail`).
        || magick_formats::codec_frame_is_a_thumbnail(path))
        && magick_fallback_is_due_with_probe(probe)
}

/// Shared body of `magick_render_is_due` and its probe-reusing form, with the only-reader answer
/// in hand (the fallback arm still asks `magick_fallback_is_due`).
fn magick_render_is_due_for(path: &Path, only_reader: bool) -> bool {
    only_reader
        || ((measured_as_nothing(path)
            // A WIC thumbnail frame is not a full answer for a raw; converter is owed it
            // (`magick_formats::codec_frame_is_a_thumbnail`).
            || magick_formats::codec_frame_is_a_thumbnail(path))
            && magick_fallback_is_due(path))
}

/// Whether ImageMagick is the reader owed `path`'s picture with nothing in hand.
///
/// CONTRACT (all must hold): `magick_formats::is_engine_picture(path)` (bytes first, then
/// name), `PreviewType::Magick::enabled()` (`image_preview_enabled`),
/// `imagemagick_render::available()`, not `refused`, not `developed` (in-hand picture), not
/// `has_page` (persisted PNG page), and for a raw sample dump `raw_geometry(path).is_some()`.
/// Callers: loader `awaiting_render` (`src/ui/preview_window/load_dispatch.rs`),
/// `magick_render_is_due`'s master-list branch. Probe-reusing form (no `Probe::read`):
/// `magick_fallback_is_due_with_probe`.
pub(super) fn magick_fallback_is_due(path: &Path) -> bool {
    magick_fallback_is_due_for(path, magick_formats::is_engine_picture(path))
}

/// Probe-reusing form of `magick_fallback_is_due`: `magick_formats::is_engine_picture_with_probe`
/// classifies the caller's probe (no `Probe::read`).
/// Caller: `magick_render_is_due_with_probe`.
pub(super) fn magick_fallback_is_due_with_probe(probe: &Probe) -> bool {
    let path = probe.path();
    magick_fallback_is_due_for(path, magick_formats::is_engine_picture_with_probe(probe))
}

/// Shared body of `magick_fallback_is_due` and its probe-reusing form with the engine-picture
/// classification in hand.
fn magick_fallback_is_due_for(path: &Path, engine_picture: bool) -> bool {
    // Bytes first, then name (`src/formats/magick_formats.rs::is_engine_picture`): a renamed
    // engine picture is still due; bytes naming another kind are not.
    engine_picture
        && PreviewType::Magick.enabled()
        && imagemagick_render::available()
        && !imagemagick_render::refused(path)
        && !imagemagick_render::developed(path)
        && !imagemagick_render::has_page(path)
        // Raw sample dump: due only when file length settles a shape (`raw_geometry`);
        // otherwise ImageMagick would refuse for lack of `-size` (wasted launch).
        && (!imagemagick_render::is_raw_sample(path)
            || imagemagick_render::raw_geometry(path).is_some())
}

/// Ask ImageMagick to develop `path` when `magick_render_is_due`, returning `(path, generation)`.
///
/// `room` (`(width, height)` px) is passed to `imagemagick_render::request` (`-resize WxH>`
/// ceiling): the display room (`src/ui/preview_window/load_dispatch.rs::PendingLoad::room`), not
/// the wait's spinner box - a picture written into a smaller box can never be drawn larger later.
/// CONTRACT: queues on the engine worker and returns immediately; completion notifies
/// `notify_magick_ready` and persists a PNG page (`imagemagick_render::read_page`) for later hovers.
pub(super) fn request_magick_render(
    path: &Path,
    generation: u64,
    room: (u32, u32),
) -> Option<(PathBuf, u64)> {
    if !magick_render_is_due(path) {
        return None;
    }

    imagemagick_render::request(path, room, generation);
    Some((path.to_path_buf(), generation))
}

/// Whether the PeaZip engine is owed a listing of `path` now.
///
/// CONTRACT: `peazip_formats::is_engine_archive(path)` (bytes first, then `[peazip]` name minus
/// `[archive]` claims) AND `PreviewType::Peazip::enabled()` (`archive_preview_enabled`) AND
/// `peazip_render::available_for(path)` (tool for this path's backend) AND not `refused` AND
/// not `listed` (`archive_listing::is_listed`, in-app or engine listing cached).
/// Callers: layout `src/ui/preview_window/dimensions.rs::page_is_on_the_way`, loader
/// `src/ui/preview_window/load_dispatch.rs` (`awaiting_render`), `request_peazip_render`, tests.
/// Probe-reusing form (no `Probe::read`): `peazip_render_is_due_with_probe`.
pub(super) fn peazip_render_is_due(path: &Path) -> bool {
    peazip_render_is_due_for(path, peazip_formats::is_engine_archive(path))
}

/// Probe-reusing form of `peazip_render_is_due`: the engine-archive classification comes from
/// `peazip_formats::is_engine_archive_with_probe(probe)` (no `Probe::read`).
/// Caller: `src/ui/preview_window/dimensions.rs::page_is_on_the_way_with`.
pub(super) fn peazip_render_is_due_with_probe(probe: &Probe) -> bool {
    peazip_render_is_due_for(
        probe.path(),
        peazip_formats::is_engine_archive_with_probe(probe),
    )
}

/// Shared body of `peazip_render_is_due` and its probe-reusing form with the engine-archive
/// classification in hand.
fn peazip_render_is_due_for(path: &Path, engine_archive: bool) -> bool {
    // Bytes first, then `[peazip]` name (`src/formats/peazip_formats.rs::is_engine_archive`):
    // a renamed archive is still the engine's; bytes naming another kind are not.
    engine_archive
        && PreviewType::Peazip.enabled()
        && peazip_render::available_for(path)
        && !peazip_render::refused(path)
        && !peazip_render::listed(path)
}

/// Ask the PeaZip engine for `path`'s listing when `peazip_render_is_due`, returning
/// `(path, generation)`; `None` otherwise.
/// CONTRACT: `peazip_render::request(path, generation)` queues on the engine worker and returns
/// immediately; completion calls `notify_peazip_ready(path, generation, ok)`.
pub(super) fn request_peazip_render(path: &Path, generation: u64) -> Option<(PathBuf, u64)> {
    if !peazip_render_is_due(path) {
        return None;
    }

    peazip_render::request(path, generation);
    Some((path.to_path_buf(), generation))
}

/// Whether the Calibre engine is owed a converted page of `path` now.
///
/// CONTRACT: `calibre_formats::is_engine_ebook(path)` (bytes first, then `[calibre]` name) AND
/// `PreviewType::Calibre::enabled()` (`ebook_preview_enabled`) AND `calibre_render::available()`
/// AND not `refused` AND `calibre_render::rendered_page(path).is_none()`.
/// Callers: layout `src/ui/preview_window/dimensions.rs::page_is_on_the_way`, loader
/// `src/ui/preview_window/load_dispatch.rs` (`awaiting_render`), `request_calibre_render`, tests.
/// Probe-reusing form (no `Probe::read`): `calibre_render_is_due_with_probe`.
pub(super) fn calibre_render_is_due(path: &Path) -> bool {
    calibre_render_is_due_for(path, calibre_formats::is_engine_ebook(path))
}

/// Probe-reusing form of `calibre_render_is_due`: the engine-ebook classification comes from
/// `calibre_formats::is_engine_ebook_with_probe(probe)` (no `Probe::read`).
/// Caller: `src/ui/preview_window/dimensions.rs::page_is_on_the_way_with`.
pub(super) fn calibre_render_is_due_with_probe(probe: &Probe) -> bool {
    calibre_render_is_due_for(
        probe.path(),
        calibre_formats::is_engine_ebook_with_probe(probe),
    )
}

/// Shared body of `calibre_render_is_due` and its probe-reusing form with the engine-ebook
/// classification in hand.
fn calibre_render_is_due_for(path: &Path, engine_ebook: bool) -> bool {
    // Bytes first, then `[calibre]` name (`src/formats/calibre_formats.rs::is_engine_ebook`).
    engine_ebook
        && PreviewType::Calibre.enabled()
        && calibre_render::available()
        && !calibre_render::refused(path)
        && calibre_render::rendered_page(path).is_none()
}

/// Ask Calibre to convert `path` when `calibre_render_is_due`, returning `(path, generation)`;
/// `None` otherwise.
/// CONTRACT: `calibre_render::request(path)` queues on the engine worker and returns at once
/// (no generation/room argument; it writes a PDF into the document cache). Polled through
/// `engine_page_answer` like the render engine.
pub(super) fn request_calibre_render(path: &Path, generation: u64) -> Option<(PathBuf, u64)> {
    if !calibre_render_is_due(path) {
        return None;
    }

    calibre_render::request(path);
    Some((path.to_path_buf(), generation))
}

/// Ask the first due reader in `path`'s kind chain and return its `(path, generation)` wait.
///
/// ORDER: snapshot `CONFIG` (`AppConfig::clone` under one short lock, guard dropped at the end
/// of that statement), then `routing::kind_of(path, &config)` -> `routing::readers_for`
/// (installed, non-refused readers in `routing::chain(kind)` order) against the owned snapshot.
/// Walk that list; each `request_*` re-checks its own due predicate and returns `None` when
/// already cached/not due; the first `Some` is returned. `None` if no reader requested work.
/// CONTRACT: no blocking wait here - every request queues on an engine thread; completion
/// arrives by message (`notify_*_ready`) or by page-polling (`engine_page_answer`).
/// CONTRACT: `room` = display room px, forwarded only to `request_office_render(path, generation,
/// room.0, room.1)` (`Reader::Office`) and `request_magick_render(path, generation, room)`
/// (`Reader::ImageMagick`); the other requests take no room.
/// GOTCHA: `routing::kind_of` can `File::open` a `.ts`/`.mts` probe
/// (`video_formats::matches_any_video_list`) despite its own doc forbidding the lock, so the
/// `CONFIG` guard is dropped before `kind_of`/`readers_for` run; both take `&AppConfig` and
/// never lock `CONFIG` (`src/formats/routing/readers.rs`).
pub(super) fn request_engine_render(
    path: &Path,
    generation: u64,
    room: (u32, u32),
) -> Option<(PathBuf, u64)> {
    // Snapshot `CONFIG` under one short lock and drop the guard at the end of this statement:
    // `kind_of` can open `.ts`/`.mts` for the MPEG-TS probe and must run with no lock held
    // (`src/formats/routing.rs::kind_of` INVARIANT).
    let config = CONFIG.lock().ok().map(|config| config.clone())?;
    let kind = crate::formats::routing::kind_of(path, &config)?;
    let readers = crate::formats::routing::readers_for(kind, path, &config);

    for reader in readers {
        let requested = match reader {
            crate::formats::routing::Reader::Office => {
                request_office_render(path, generation, room.0, room.1)
            }
            crate::formats::routing::Reader::LibreOffice => request_libre_render(path, generation),
            crate::formats::routing::Reader::ImageMagick => {
                request_magick_render(path, generation, room)
            }
            crate::formats::routing::Reader::PeaZip => request_peazip_render(path, generation),
            crate::formats::routing::Reader::Calibre => request_calibre_render(path, generation),

            // No engine wait: Native is the app's own reader; Ffmpeg's player starts where the
            // video is shown; WebView2 is handed over to the browser window, not a page wait;
            // F3d draws in an external f3d window (`src/ui/preview_window/f3d_player.rs`).
            crate::formats::routing::Reader::Native
            | crate::formats::routing::Reader::Ffmpeg
            | crate::formats::routing::Reader::F3d
            | crate::formats::routing::Reader::WebView2 => None,
        };

        if requested.is_some() {
            return requested;
        }
    }

    None
}

/// What a cache-writing engine has answered about `path`: `Some(true)` page landed,
/// `Some(false)` engine refused the file, `None` nothing yet or no watched engine owns it.
///
/// Covers the external render engine (LibreOffice/CLI) and Calibre; neither sends a message,
/// so presence is read from the document cache (`office_preview::engine_page_for` or the
/// engine's `rendered_page`, `calibre_render::rendered_page`). `(true, _)` wins over refusal.
/// THROTTLE: one global `LAST_ASKED` clock, not per path - any call within `ENGINE_PAGE_POLL`
/// (150 ms, `src/ui/preview_window/tick.rs`) returns `None`, even for another path; `None`
/// means "poll again next tick", not "no page". The ask costs a content probe, folder index and
/// cache metadata reads (`fs::metadata`), so it is not paid on every (15 ms) tick.
/// Callers: `src/ui/preview_window/event_loop.rs` (hover `page_render_pending`, pin awaiting
/// box, cold pin wait).
pub(super) fn engine_page_answer(path: &Path) -> Option<bool> {
    // One global throttle shared by all paths: hover and pin callers in the same tick cost one
    // disk read; initialized already expired so the first call passes.
    static LAST_ASKED: Lazy<Mutex<Instant>> =
        Lazy::new(|| Mutex::new(Instant::now() - ENGINE_PAGE_POLL));

    let mut last = match LAST_ASKED.lock() {
        Ok(last) => last,
        Err(poisoned) => poisoned.into_inner(),
    };
    if last.elapsed() < ENGINE_PAGE_POLL {
        return None;
    }
    // Timestamp is recorded and the guard dropped before any disk read: a lock held across a
    // read blocks every other thread of the app for the duration of the I/O.
    *last = Instant::now();
    drop(last);

    // Which engine owes the page is asked of the file (same choice as the request side):
    // Calibre first (`calibre_formats::is_engine_ebook`), else the external render engine
    // (`external_engine_for`; `None` -> nothing to watch). An engine never asked has no page.
    let (drawn, refused) = if calibre_formats::is_engine_ebook(path) {
        (
            calibre_render::rendered_page(path).is_some(),
            calibre_render::refused(path),
        )
    } else {
        let (engine, kind) = external_engine_for(path)?;
        external_page_status(path, engine, kind == Some(PreviewType::Document))
            .unwrap_or((false, false))
    };

    match (drawn, refused) {
        (true, _) => Some(true),
        (false, true) => Some(false),
        (false, false) => None,
    }
}
