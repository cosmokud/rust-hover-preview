//! Single source of truth for file kind ownership, claim order, and who draws a file.
//!
//! INVARIANT: [`CLAIMS`] is the one claim order every kind question asks — video, audio, ebook,
//! archives, peazip, calibre, document, libre, magick, design, vector, text, fonts, models,
//! images. A name-level tie resolves to the earlier kind here. Callers: hook, loader,
//! layout (`src/ui/preview_window/dimensions.rs`), pin navigation, and `content_type` (turning
//! signature names back into a kind via [`kind_of_content_name`] ->
//! `src/formats/content_type/probe.rs::kind_claiming`).
//!
//! Two questions differ in one place: [`kind_of`]/[`kind_of_with_facts`] ask about a real file
//! (`Asked::File`: `ts`/`mts` settled by reading MPEG-TS bytes); [`kind_of_name`] and
//! [`kind_of_content_name`] ask the name only (`Asked::Name`) because content already answered
//! (see [`Asked`]).
//!
//! [`resolve`] returns the full [`Route`] in one call (named kind, content override, book half,
//! drawing half, [`DrawnBy`]) so no caller re-derives per-kind predicates and drifts. Reader
//! availability/order is deliberately separate: it depends on the machine and run, not the file
//! (`src/formats/routing/readers.rs::readers_for`).
//!
//! Lists live in `config.ini` as rows of [`crate::formats::lists`]
//! (`src/formats/lists/list_store.rs::LISTS`); this module owns only claim order and what each
//! kind is drawn by ([`chain`]).

use crate::config::config::{AppConfig, PreviewType, TransparentBackground};
use crate::formats::{
    archive_formats, audio_formats, f3d_render, lists, model_formats, native_formats::NativeJob,
    video_formats,
};
use crate::readers::pdf_preview;
use crate::readers::svg_preview;
use std::path::Path;

mod readers;

pub use readers::{readers_for, Reader};

/// What a claim is asked of: a real file (content probe allowed) or an already-answered name.
///
/// GOTCHA: load-bearing only for `ts`/`mts`, shared by the video and text lists. `Asked::File`
/// settles them by reading MPEG-TS packets (`File::open`); `Asked::Name` matches by name alone
/// (`video_formats::claims_any_video_name`). `content_type` uses `Asked::Name` through
/// `kind_of_content_name` because it has already classified the bytes.
#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Asked {
    /// Real path; `ts`/`mts` are probed from file bytes (`video_formats::matches_any_video_list`).
    File,
    /// Name only; caller already holds the content answer (no video `File::open`).
    Name,
}

/// The category a pin's Previous/Next walk treats as the same kind as the anchor file.
///
/// Folds per-reader [`PreviewType`] claims into user-facing groups: a folder of artwork steps
/// `psd -> svg`, camera raws count as images, a `.docx` is a document whichever engine draws it.
/// Used by `src/ui/preview_window/pin_navigation.rs`; `PinNavFileTypes::Category` ("Same
/// Category" under `Pin Mode -> Navigation -> Image/Video/Audio/Others`) compares these.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum NavCategory {
    Images,
    Video,
    Audio,
    Documents,
    Archives,
    Text,
    Fonts,
    Design,
}

/// Maps a [`PreviewType`] to its [`NavCategory`].
///
/// CONTRACT: exhaustive (no default) so a new kind cannot compile without a category. Engine
/// halves share their base kind's group: `Magick -> Images` (also shares
/// `image_preview_enabled`), `Ebook|Calibre|Document|Libre -> Documents`,
/// `Archives|Peazip -> Archives`; `Design|Vector|Models -> Design`.
pub fn nav_category(kind: PreviewType) -> NavCategory {
    match kind {
        PreviewType::Images | PreviewType::Magick => NavCategory::Images,
        PreviewType::Videos => NavCategory::Video,
        PreviewType::Audio => NavCategory::Audio,
        PreviewType::Ebook | PreviewType::Calibre | PreviewType::Document | PreviewType::Libre => {
            NavCategory::Documents
        }
        PreviewType::Archives | PreviewType::Peazip => NavCategory::Archives,
        PreviewType::Text => NavCategory::Text,
        PreviewType::Fonts => NavCategory::Fonts,
        PreviewType::Design | PreviewType::Vector | PreviewType::Models => NavCategory::Design,
    }
}

/// One claim in [`CLAIMS`]: returns the [`PreviewType`] that claims the path, if any.
///
/// Returns a kind rather than bool because [`claim_images`] can redirect an `svg`/`svgz` name
/// still held by a hand-edited `[image]` list to `PreviewType::Vector`.
///
/// `entry` is the hover's single `head::Facts` read (`None` for `Asked::Name`). Claims using
/// it: `claim_video`/`claim_audio` (probe verdict key), `claim_ebook` -> `page_of`
/// (`needs_download` for cloud `.ai`), `claim_libre`/`claim_models`
/// (`model_formats::claims_content`). See [`claims`].
///
/// Every claim is a function rather than table data because several are not a bare list lookup
/// (video bytes, audio probe, ebook page half, text secret/extensionless rules, DXF/model
/// content, SVG redirect). Which list row names which kind lives only in [`named_as`].
type Claim =
    fn(&Path, &AppConfig, Asked, Option<&crate::formats::head::Facts>) -> Option<PreviewType>;

/// Claim order, asked top to bottom by [`claims`].
///
/// ORDER (load-bearing):
/// - `claim_video` first: only content settles `ts`/`mts` shared with the text lists; an
///   MPEG-TS file is `Videos`, anything else falls through to the text claim.
/// - `claim_audio` next: accepts a container whose audio-only probe verdict `claim_video`
///   declined; also wins shared `mpc` over `claim_magick`.
/// - `claim_archives` before `claim_peazip`, `claim_document` before `claim_libre`, and
///   `claim_ebook` before the rest: shared names resolve to the earlier kind.
/// - `claim_models` before `claim_images`; `claim_images` is last and redirects an `svg`/`svgz`
///   name still in `[image]` to `Vector` (see [`claim_images`]).
///
/// Ties not settled here are normally resolved earlier by `content_type::probe::GUARDS`.
const CLAIMS: &[Claim] = &[
    claim_video,
    claim_audio,
    claim_ebook,
    claim_archives,
    claim_peazip,
    claim_calibre,
    claim_document,
    claim_libre,
    claim_magick,
    claim_design,
    claim_vector,
    claim_text,
    claim_fonts,
    claim_models,
    claim_images,
];

/// One file's full route, built once by [`resolve`] so every caller reads the same answers.
///
/// Collects `content` (`content_type::answer`), `named` (`kind_of_with_facts`), `page` (asked
/// only when `named == Some(Ebook)`, else `Comic`), `drawing` (`drawing_of` by name), and
/// `drawn_by` ([`DrawnBy`]). Callers read fields instead of re-deriving per-kind predicates
/// (a missing kind used to mean a preview drawn at the wrong scale).
///
/// GOTCHA: `resolve` does NOT check gates (`enabled_in`) or engine availability; `drawn_by` is
/// a claim classification, and `readers_for` resolves machine availability separately. A caller
/// wanting only the kind should call [`kind_of`]/[`kind_of_with_facts`] instead.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Route {
    /// `content_type::answer(probe, config)`: `Unknown` = no opinion (name decides), `Foreign` =
    /// bytes name no previewable kind.
    pub content: crate::formats::content_type::Content,
    /// The kind `config`'s name lists claim via [`kind_of_with_facts`], or `None` if excluded or
    /// unclaimed.
    pub named: Option<PreviewType>,
    /// Book half from [`page_of`] (only when `named == Some(Ebook)`) or `Comic` otherwise.
    pub page: Page,
    /// Vector half from [`drawing_of`]: `Svg` for `svg`/`svgz`, else `Replayed`.
    pub drawing: Drawing,
    /// `WebView` (Svg/FontSpecimen/Html), `MediaEngine` (Videos), `Card`
    /// (Archives/Peazip/Text/Audio), `Native(job)` (Images/Design/Vector-replayed/Ebook), or
    /// `Nothing` (engine kinds `Document|Libre|Calibre|Magick|Models`, or no effective kind:
    /// `Content::Foreign`, or `Content::Unknown` with `named == None`).
    pub drawn_by: DrawnBy,
}

/// Who draws a file, in one exhaustive per-kind answer (see [`drawn_by_of`]).
///
/// CONTRACT: engine-drawn kinds `Document|Libre|Calibre|Magick|Models` map to `Nothing`: their
/// reader is chosen from machine state by `src/formats/routing/readers.rs::readers_for`, not a
/// `NativeJob`. `Peazip`'s engine listing maps to `Card` (listing painted in this app's box).
/// GOTCHA: gates (`enabled_in`) and install checks are NOT asked here.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum DrawnBy {
    /// A reader of this app's own draws it in this app's window. `NativeJob` is the coarse route
    /// hint (`drawn_by_of` uses Picture/Project/Metafile/Pdf/Comic); exact job comes from
    /// `src/formats/native_formats.rs::job_for`.
    Native(NativeJob),
    /// A video: player chosen in `src/ui/preview_window/video_hw.rs::VideoRoute` — media engine
    /// draws into this app's own window; a hovered `Ffplay`/`Mpv` film uses the player's own
    /// window (or the hover host), while a pinned one of either stands in the pin's own window
    /// (`pin_film_host`; see
    /// `src/ui/preview_window/pin_lifecycle.rs::pin_should_stand_in_its_own_window`).
    MediaEngine,
    /// Painted into the layout's box: an archive listing (native or PeaZip), a page of text, or
    /// a sound's card.
    Card,
    /// The browser engine's window is the preview — an SVG document, a font specimen, or a page
    /// of HTML (see [`WebPage`]).
    WebView(WebPage),
    /// No `NativeJob`: either no effective kind (`Content::Foreign`, or `Content::Unknown` with
    /// `named == None`), or the kind is engine-drawn (`Document`, `Libre`, `Calibre`, `Magick`,
    /// `Models`). Not a gate result.
    Nothing,
}

/// The browser-engine-drawn kinds; `DrawnBy::WebView` carries exactly one of these.
///
/// CONTRACT: at most one per file; `drawn_by_of` matches on the kind instead of three booleans
/// in a caller-remembered order. `svg_preview::is_svg_file` and `text_formats::is_html_extension`
/// decide `Svg`/`Html` by name; `FontSpecimen` is the `Fonts` kind.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum WebPage {
    /// SVG document (`svg`/`svgz`), drawn by the engine at the box `svg_preview::measure` gives.
    Svg,
    /// Font specimen: this app reads the `cmap`/`name` tables (`src/readers/font_preview.rs`),
    /// the engine draws the glyphs.
    FontSpecimen,
    /// HTML page (`html`/`htm`), laid out by the engine rather than painted here.
    Html,
}

/// Backdrop a preview is composited over; each variant maps to one tray `*_background` setting
/// in [`backdrop_value`].
///
/// GOTCHA: `Dds` is never returned by [`backdrop_of`] — `src/ui/preview_window/pin_model.rs::preview_background`
/// maps `MediaType::Dds` to it for pinned previews, and `engine_render::current_background`
/// keeps its default for the poisoned-lock fallback.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Backdrop {
    /// Picture backdrop; also the fallback every kind not named below keeps.
    Image,
    /// Font specimen backdrop: a page of its own (default white).
    Font,
    /// Texture backdrop: `.dds` alpha is often a mask or unfilled channel, not transparency
    /// (default white; only `Black`/`White` are offered).
    Dds,
    /// Design document backdrop (transparency is the document's own).
    Design,
    /// Drawing backdrop (SVG, metafile, EPS); WebView2 takes only a colour, so the wrapper page
    /// paints the squares (`src/engines/webview_preview/pages.rs::frame_page`).
    Vector,
    /// HTML page backdrop: a page the engine brings (default white).
    Html,
}

/// Backdrop for a file of `kind`, with `web` overriding by name for the browser's three.
///
/// CONTRACT: exhaustive over `PreviewType` (no default) so a new kind must choose a backdrop.
/// `web` wins first; then kind: `Images|Magick|Models -> Image`, `Fonts -> Font`, `Design ->
/// Design`, `Vector -> Vector`, every other kind (`Videos|Audio|Ebook|Archives|Peazip|Calibre|
/// Document|Libre|Text`) -> `Image`. GOTCHA: never returns `Backdrop::Dds` (see [`Backdrop`]).
pub fn backdrop_of(kind: PreviewType, web: Option<WebPage>) -> Backdrop {
    // ORDER: `web` first. `engine_render::engine_background` passes `PreviewType::Vector` for
    // every engine-drawn file and relies on `web` to pick `Font`/`Html`/`Vector`; an HTML file's
    // kind is `Text` and an `svg` still in a hand-edited `[image]` is `Images` (both would
    // otherwise fall to `Backdrop::Image`).
    match web {
        Some(WebPage::FontSpecimen) => return Backdrop::Font,
        Some(WebPage::Html) => return Backdrop::Html,
        Some(WebPage::Svg) => return Backdrop::Vector,
        None => {}
    }

    match kind {
        PreviewType::Images | PreviewType::Magick | PreviewType::Models => Backdrop::Image,
        PreviewType::Fonts => Backdrop::Font,
        PreviewType::Design => Backdrop::Design,
        PreviewType::Vector => Backdrop::Vector,
        // GOTCHA: engine pages, PDF/comic pages, text frames, listings and audio cards all use
        // `Backdrop::Image` (`image_background`) — see `DEFAULT_IMAGE_BACKGROUND` contract in
        // `src/config/config/setting_types.rs`.
        PreviewType::Videos
        | PreviewType::Audio
        | PreviewType::Ebook
        | PreviewType::Archives
        | PreviewType::Peazip
        | PreviewType::Calibre
        | PreviewType::Document
        | PreviewType::Libre
        | PreviewType::Text => Backdrop::Image,
    }
}

/// Reads the `*_background` field `backdrop` names from `config` (no lock; caller supplies
/// config). Includes `Dds` although [`backdrop_of`] never returns it.
pub fn backdrop_value(backdrop: Backdrop, config: &AppConfig) -> TransparentBackground {
    match backdrop {
        Backdrop::Image => config.image_background,
        Backdrop::Font => config.font_background,
        Backdrop::Dds => config.dds_background,
        Backdrop::Design => config.design_background,
        Backdrop::Vector => config.vector_background,
        Backdrop::Html => config.html_background,
    }
}

/// Builds one file's full [`Route`] from the already-read `probe` and `config`.
///
/// `probe` is handed in so callers read the directory entry once (`Probe::facts` supplies the
/// single `head::Facts`; see `src/formats/content_type/probe.rs::Probe`).
///
/// INVARIANT: do not call with the global `CONFIG` lock held — `kind_of_with_facts` with
/// `Asked::File` can `File::open` a `.ts`/`.mts` for the MPEG-TS probe
/// (`src/formats/video_formats.rs::matches_any_video_list_in`).
pub fn resolve(
    path: &Path,
    config: &AppConfig,
    probe: &crate::formats::content_type::Probe,
) -> Route {
    // ORDER: `config.excludes(path)` before everything. An excluded file gets content Foreign,
    // named None, page Comic, drawn_by Nothing; `drawing` is still computed from the name.
    if config.excludes(path) {
        return Route {
            content: crate::formats::content_type::Content::Foreign,
            named: None,
            page: Page::Comic,
            drawing: drawing_of(path),
            drawn_by: DrawnBy::Nothing,
        };
    }

    let content = crate::formats::content_type::answer(probe, config);
    let named = kind_of_with_facts(path, config, probe.facts());

    let page = named
        .filter(|kind| *kind == PreviewType::Ebook)
        .map(|_| page_of(path, config, probe.facts()))
        .unwrap_or(Page::Comic);

    let drawing = drawing_of(path);
    let drawn_by = drawn_by_of(content, named, page, drawing, path);

    Route {
        content,
        named,
        page,
        drawing,
        drawn_by,
    }
}

/// Derives [`DrawnBy`] from `content`, `named`, `page`, `drawing` and `path`; no disk I/O.
///
/// ORDER: (1) `web` closure — `named` checked first, then `Content::Kind`; if it finds one of
/// the browser's three, return `WebView`. (2) Effective kind: `Content::Kind(k)` wins over
/// `named`; `Foreign` -> none; `Unknown` -> `named`. (3) Kind maps to its arm below.
///
/// GOTCHA: `web` gives `named` priority over `content`, while the plain kind step gives bytes
/// priority over name (`named` only used for `Content::Unknown`).
fn drawn_by_of(
    content: crate::formats::content_type::Content,
    named: Option<PreviewType>,
    page: Page,
    drawing: Drawing,
    path: &Path,
) -> DrawnBy {
    use crate::formats::content_type::Content;

    // ORDER: `named` first, then `content`. A named `Vector`/`Svg`, `Fonts`, or `Text`+HTML
    // extension keeps the browser even when bytes say another kind; a file whose bytes name
    // one of the three (and whose name does not) still goes to the browser.
    let web = |named: Option<PreviewType>, content: Content| match named {
        Some(PreviewType::Vector) if drawing == Drawing::Svg => Some(WebPage::Svg),
        Some(PreviewType::Fonts) => Some(WebPage::FontSpecimen),
        Some(PreviewType::Text) if crate::formats::text_formats::is_html_extension(path) => {
            Some(WebPage::Html)
        }
        // Bytes name one of the three but `named` did not: still the browser's.
        _ => match content {
            Content::Kind(PreviewType::Vector) if drawing == Drawing::Svg => Some(WebPage::Svg),
            Content::Kind(PreviewType::Fonts) => Some(WebPage::FontSpecimen),
            Content::Kind(PreviewType::Text)
                if crate::formats::text_formats::is_html_extension(path) =>
            {
                Some(WebPage::Html)
            }
            _ => None,
        },
    };

    let web = web(named, content);
    if let Some(web) = web {
        return DrawnBy::WebView(web);
    }

    // After web: effective kind. Bytes outrank the name; `Unknown` falls back to `named`.
    // `Videos` maps to `MediaEngine` (external player window, see `video_hw`).
    let kind = match content {
        Content::Kind(kind) => Some(kind),
        Content::Foreign => None,
        Content::Unknown => named,
    };

    match kind {
        Some(PreviewType::Videos) => DrawnBy::MediaEngine,
        // Card kinds: painted into the box the layout planned, not scaled within it — archive
        // listings (`Archives`, and `Peazip`'s engine listing), `Text`, `Audio`'s card. A font
        // specimen is not a card (own page size, laid out like a page).
        Some(PreviewType::Archives)
        | Some(PreviewType::Peazip)
        | Some(PreviewType::Text)
        | Some(PreviewType::Audio) => DrawnBy::Card,
        Some(PreviewType::Images) => DrawnBy::Native(NativeJob::Picture),
        Some(PreviewType::Design) => DrawnBy::Native(NativeJob::Project),
        Some(PreviewType::Vector) => match drawing {
            Drawing::Svg => DrawnBy::WebView(WebPage::Svg),
            // GOTCHA: route hint only; `native_formats::drawing_job` picks Metafile vs Eps.
            Drawing::Replayed => DrawnBy::Native(NativeJob::Metafile),
        },
        Some(PreviewType::Ebook) => DrawnBy::Native(match page {
            Page::Pdf => NativeJob::Pdf,
            Page::Comic => NativeJob::Comic,
        }),
        // Unreachable fallback: `named == Fonts` or `Content::Kind(Fonts)` already returned
        // `WebView(FontSpecimen)` through `web`; kept for exhaustiveness.
        Some(PreviewType::Fonts) => DrawnBy::WebView(WebPage::FontSpecimen),
        // Engine-drawn kinds (four engine halves sharing a base gate: `Document`, `Libre`,
        // `Calibre`, `Magick`; plus `Models`, whose only reader is f3d) and unclaimed `None`:
        // no `NativeJob` (reader chosen by `readers_for`); for `None` the loader falls back to
        // the picture path (`src/ui/preview_window/load_dispatch.rs::load_media_of_kind`).
        Some(PreviewType::Calibre)
        | Some(PreviewType::Document)
        | Some(PreviewType::Libre)
        | Some(PreviewType::Magick)
        | Some(PreviewType::Models)
        | None => DrawnBy::Nothing,
    }
}

/// The kind claiming `path` (`CLAIMS` order), or `None` if excluded or unclaimed.
///
/// CONTRACT: checks `config.excludes(path)` first. Uses `Asked::File`, so `ts`/`mts` are
/// settled by `File::open` (`video_formats::matches_any_video_list`). INVARIANT: do not call
/// with the global `CONFIG` lock held (see `video_formats::matches_any_video_list_in`); this
/// function itself never locks `CONFIG`.
///
/// A caller holding `head::Facts` uses [`kind_of_with_facts`] (no second `fs::metadata`).
/// Callers wanting the full route use [`resolve`].
pub fn kind_of(path: &Path, config: &AppConfig) -> Option<PreviewType> {
    if config.excludes(path) {
        return None;
    }
    claims(path, config, Asked::File, None)
}

/// First enabled usable custom preset claiming `path`, or `None`.
///
/// CONTRACT: `None` when `custom_preview_enabled` is false or `config.excludes(path)` matches
/// (global exclusions outrank presets), else first preset in `custom_preset_order` (top wins
/// shared extensions) where `enabled && is_usable() && claims(path)`. Claim is extension-only
/// (`CustomPreset::claims`), no file bytes read and no `CONFIG` lock; safe for hook callbacks.
/// XREF: `src/config/config/custom_presets.rs::preset_for` (aliased `custom_preset_for` in
/// `src/config/config.rs`). Asked before [`kind_of`] everywhere (`custom_preview` roads,
/// `src/shell/explorer_hook/probe_trace.rs::is_media_file_with_facts`).
pub fn custom_preset_for<'a>(
    path: &Path,
    config: &'a AppConfig,
) -> Option<&'a crate::config::config::CustomPreset> {
    crate::config::config::custom_preset_for(config, path)
}

/// Preset claiming `path` plus its resolved program path: [`custom_preset_for`] +
/// [`resolve_a_custom_presets_program`]. Same rule as
/// `src/ui/preview_window/custom_preview.rs::the_preset_that_draws` and [`is_custom_preview`];
/// a preset whose program does not resolve claims nothing.
pub fn custom_preset_that_draws(
    path: &Path,
    config: &AppConfig,
    resolve: impl FnOnce(&str) -> Option<String>,
) -> Option<(crate::config::config::CustomPreset, String)> {
    let preset = custom_preset_for(path, config)?.clone();
    resolve_a_custom_presets_program(preset, resolve)
}

/// Resolves `preset.exe_path()` through `resolve`; `Some((preset, exe))` or `None`.
/// Split from [`custom_preset_that_draws`] so callers that snapshot the preset under `CONFIG`
/// can drop the guard before resolving the program (see
/// `src/ui/preview_window/custom_preview.rs::the_preset_that_draws`).
pub fn resolve_a_custom_presets_program(
    preset: crate::config::config::CustomPreset,
    resolve: impl FnOnce(&str) -> Option<String>,
) -> Option<(crate::config::config::CustomPreset, String)> {
    let exe = resolve(preset.exe_path()?)?;
    Some((preset, exe))
}

/// Whether a custom preset claims `path` AND its program resolves on this machine.
///
/// Same rule as `custom_preview::show`/`open_fully`/`a_preset_claims` and the hook's cached
/// `HookSession::is_custom_preview`. Callers: `src/shell/explorer_hook/probe_trace.rs`,
/// `src/ui/preview_window/event_loop.rs` (Refresh hides a custom preview whose preset stopped
/// resolving). Does not check `PreviewType` gates.
pub fn is_custom_preview(path: &Path, config: &AppConfig) -> bool {
    custom_preset_that_draws(
        path,
        config,
        crate::ui::preview_window::custom_preview_resolved_exe,
    )
    .is_some()
}

/// [`kind_of`] with the caller's already-read `head::Facts` (one `fs::metadata` per hover
/// instead of one per question; see `src/formats/content_type/probe.rs::Probe`).
///
/// CONTRACT: same excludes check and `Asked::File` video probe (`ts`/`mts` still `File::open`);
/// `facts: None` falls back to `head::Facts::read(path)` inside `claims`.
pub fn kind_of_with_facts(
    path: &Path,
    config: &AppConfig,
    facts: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    if config.excludes(path) {
        return None;
    }
    claims(path, config, Asked::File, facts)
}

/// Kind for `path` asked by name only (`Asked::Name`, no video content probe); checks
/// `config.excludes(path)` first.
///
/// Used where content already answered or opening the file is forbidden (e.g.
/// `src/ui/preview_window/pin_drop.rs::the_pin_can_show`, walk scans, `content_type` tests).
/// NOT the form `content_type` asks: it calls [`kind_of_content_name`] (no exclusion check).
/// GOTCHA: `Asked::Name` still calls `audio_formats::probed_audio_only(path)` (one
/// `fs::metadata` via `head::key`) through `claim_video`/`claim_audio`, and `claim_ebook` ->
/// `page_of` -> `pdf_preview::is_pdf_file_in` still stats (`needs_download`) and opens a local
/// `.ai` for `has_pdf_header`.
pub fn kind_of_name(path: &Path, config: &AppConfig) -> Option<PreviewType> {
    if config.excludes(path) {
        return None;
    }
    claims(path, config, Asked::Name, None)
}

/// Kind for a signature name (`Asked::Name`) with NO `config.excludes` check.
///
/// `content_type` (`src/formats/content_type/probe.rs::kind_claiming`) asks this on synthetic
/// `content.<name>` paths: user exclusions target real user files, not content-format names (a
/// `.bin` whose bytes are a PNG is not an excluded `.png`). Real paths use [`kind_of_name`].
pub(crate) fn kind_of_content_name(path: &Path, config: &AppConfig) -> Option<PreviewType> {
    claims(path, config, Asked::Name, None)
}

/// Whether `kind`'s own list row claims `path` (excludes checked first), independent of the
/// claim order and of gates.
///
/// CONTRACT: differs from [`kind_of`] in asking one row, so a name two rows hold is true for
/// both kinds here (`dxf` is true for `Libre` and `Models`; `dif` for `Videos` and `Libre`;
/// `mpc` for `Audio` and `Magick`; `vhd` for `Peazip` and `Text`). Layout measures several kinds
/// per file through [`previewed_as`] and wants both; the loader wants one answer and calls
/// [`kind_of`].
///
/// Exhaustive over `PreviewType` (no default) so a new kind must name its row.
///
/// GOTCHA: `Videos` calls `video_formats::matches_any_video_list`, which does `File::open` on
/// `ts`/`mts` (MPEG-TS probe). A caller holding the `CONFIG` lock must not ask `Videos` here;
/// every other row is in-memory.
pub fn named_as(path: &Path, config: &AppConfig, kind: PreviewType) -> bool {
    if config.excludes(path) {
        return false;
    }

    match kind {
        // Both video rows (`[video]` + `[ffmpeg]`): row membership selects the engine, not the
        // kind. GOTCHA: `matches_any_video_list` opens `ts`/`mts` (see doc above).
        PreviewType::Videos => video_formats::matches_any_video_list(path, config),
        // `TEXT` extensions + `NAMES` whole names; secret files blocked by
        // `text_dont_preview_secrets`, extensionless allowed by `text_show_extensionless`.
        PreviewType::Text => {
            !(config.text_dont_preview_secrets
                && crate::formats::secret_files::is_secret_file(path))
                && (lists::TEXT.claims(path, config)
                    || lists::NAMES.claims(path, config)
                    || (config.text_show_extensionless
                        && crate::formats::text_formats::is_extensionless(path)))
        }
        PreviewType::Audio => lists::AUDIO.claims(path, config),
        PreviewType::Ebook => lists::EBOOK.claims(path, config),
        PreviewType::Archives => archive_formats::claims_in(path, lists::ARCHIVE.entries(config)),
        PreviewType::Peazip => lists::PEAZIP.claims(path, config),
        PreviewType::Calibre => lists::CALIBRE.claims(path, config),
        PreviewType::Document => lists::OFFICE.claims(path, config),
        PreviewType::Libre => lists::LIBRE.claims(path, config),
        PreviewType::Magick => lists::MAGICK.claims(path, config),
        PreviewType::Design => lists::DESIGN.claims(path, config),
        PreviewType::Vector => lists::VECTOR.claims(path, config),
        PreviewType::Fonts => lists::FONT.claims(path, config),
        // `F3D` row only (no install/content check here). Default list is f3d readers minus
        // names other default lists claim; shared `dxf` is split by content in `claim_libre` /
        // `claim_models`.
        PreviewType::Models => lists::F3D.claims(path, config),
        PreviewType::Images => lists::IMAGE.claims(path, config),
    }
}

/// `named_as(path, config, kind) && kind.enabled_in(config)`: list membership AND tray gate.
///
/// CONTRACT: engine halves share their base gate (`PreviewType::enabled_in`: `Magick ->
/// image_preview_enabled`, `Calibre -> ebook_preview_enabled`, `Peazip ->
/// archive_preview_enabled`, `Libre -> document_preview_enabled`, `Models ->
/// f3d_preview_enabled`). GOTCHA: `Videos` inherits `named_as`'s `File::open` on `ts`/`mts`;
/// do not call under the `CONFIG` lock.
pub fn previewed_as(path: &Path, config: &AppConfig, kind: PreviewType) -> bool {
    named_as(path, config, kind) && kind.enabled_in(config)
}

fn claims(
    path: &Path,
    config: &AppConfig,
    asked: Asked,
    entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    // ORDER: one `Facts::read` for the whole walk (skipped for `Asked::Name`); passed to
    // claim_video/claim_audio (probe key), claim_ebook -> page_of (needs_download),
    // claim_libre/claim_models (claims_content). `asked` alone decides whether `claim_video`
    // opens `ts`/`mts` (`matches_any_video_list` vs `claims_any_video_name`).
    //
    // GOTCHA: `Asked::Name` passes `entry = None`, but claim_video/claim_audio still call
    // `audio_formats::probed_audio_only(path)`, which rebuilds `head::key(path)` via
    // `fs::metadata` (one metadata call per name tried by `kind_claiming`).
    let read;
    let entry = match asked {
        Asked::File => match entry {
            Some(entry) => Some(entry),
            None => {
                read = crate::formats::head::Facts::read(path);
                read.as_ref()
            }
        },
        // `Asked::Name`: no entry. Probe claims fall back to `probed_audio_only(path)`; a
        // missing file keys as mtime None/len 0 and is never in the map, like any unprobed file.
        Asked::Name => None,
    };

    CLAIMS
        .iter()
        .find_map(|claim| claim(path, config, asked, entry))
}

/// `Videos`: either video row (`[video]` + `[ffmpeg]`) claims the path, UNLESS the audio-only
/// probe verdict recorded for this file version says its streams hold sound and no picture.
///
/// ORDER: probe verdict is checked before list membership; a declined container (e.g. an `.mp4`
/// with no video stream) reaches `claim_audio` next. `Asked::File` settles `ts`/`mts` by
/// `File::open` (`video_formats::matches_any_video_list`); `Asked::Name` matches names only
/// (`video_formats::claims_any_video_name`). Verdict recorded by
/// `src/ui/preview_window/video_probe.rs` after `audio_track::ask` finds a playable sound;
/// XREF `src/formats/audio_formats.rs::{probed_audio_only, probed_audio_only_in}`.
fn claim_video(
    path: &Path,
    config: &AppConfig,
    asked: Asked,
    entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    // Entry-keyed memory lookup (`probed_audio_only_in`, no I/O); fall back to
    // `probed_audio_only(path)` (one `fs::metadata` via `head::key`) only when no entry was
    // handed in (`Asked::Name` or a caller passing `None`).
    let probed = match entry.map(crate::formats::head::Facts::key) {
        Some(key) => audio_formats::probed_audio_only_in(key),
        None => audio_formats::probed_audio_only(path),
    };
    if probed {
        return None;
    }

    let claimed = match asked {
        Asked::File => video_formats::matches_any_video_list(path, config),
        Asked::Name => video_formats::claims_any_video_name(path, config),
    };

    claimed.then_some(PreviewType::Videos)
}

/// `Audio`: the `[audio]` list names the path, OR the audio-only probe verdict is recorded for
/// its version — a container of a video-list name whose streams hold sound and no picture
/// (see `audio_formats::probed_audio_only`; recorded in `src/ui/preview_window/video_probe.rs`
/// after `src/readers/audio_track.rs::ask` finds a playable sound).
///
/// ORDER: second, beside `claim_video`: accepts exactly what `claim_video` declined from the
/// same verdict. Also wins shared `mpc` over `claim_magick` (Audio asked first).
fn claim_audio(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    let named = lists::AUDIO.claims(path, config);
    // Same entry-keyed probe lookup as `claim_video`.
    let probed = match entry.map(crate::formats::head::Facts::key) {
        Some(key) => audio_formats::probed_audio_only_in(key),
        None => audio_formats::probed_audio_only(path),
    };

    (named || probed).then_some(PreviewType::Audio)
}

/// Which half of `PreviewType::Ebook` a file is: PDF page vs comic container.
///
/// Both halves share the `ebook_preview_enabled` gate and are one kind; the reader differs
/// (`NativeJob::Pdf` vs `NativeJob::Comic`, `src/formats/native_formats.rs::page_job`), so
/// [`page_of`] settles the half once for route and loader.
///
/// Page shapes: an `[ebook]` name with a PDF spelling (`pdf`/`pdfa`/`epdf`, see
/// `src/formats/ebook_formats.rs::page_spelling`) or an `*.ai` whose bytes carry a PDF header
/// (`src/readers/pdf_preview.rs::is_pdf_file_in_of`); every other `[ebook]` name is a comic.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Page {
    /// PDF page (or `.ai` with a PDF header), drawn by the Windows PDF engine.
    Pdf,
    /// Comic container: first plate decoded (`src/readers/comic_preview.rs`).
    Comic,
}

/// `Page::Pdf` when `lists::EBOOK` claims `path` AND its extension is a PDF page spelling
/// (`pdf`/`pdfa`/`epdf`, `ebook_formats::page_spelling`), or when `path` is `*.ai` whose bytes
/// carry a PDF header; otherwise `Page::Comic`.
///
/// CONTRACT: returns `Comic` for any non-book too — callers must know the file is `Ebook`
/// (`resolve` only calls this when `named == Some(Ebook)`). `entry: Some(facts)` passes
/// `facts.needs_download()` so a cloud `.ai` placeholder is NOT opened; `None` calls
/// `pdf_preview::is_pdf_file_in`, which reads cloud state itself. A local `.ai` still opens
/// the file for `has_pdf_header` (`PDF_HEADER` check in `pdf_preview::is_pdf_file_in_of`).
pub fn page_of(
    path: &Path,
    config: &AppConfig,
    entry: Option<&crate::formats::head::Facts>,
) -> Page {
    let list = lists::EBOOK.entries(config);
    let is_page = match entry {
        Some(facts) => pdf_preview::is_pdf_file_in_of(path, list, facts.needs_download()),
        None => pdf_preview::is_pdf_file_in(path, list),
    };

    if is_page {
        Page::Pdf
    } else {
        Page::Comic
    }
}

/// `Ebook` (page this app draws itself): `lists::EBOOK` claims the path, OR [`page_of`] says
/// `Page::Pdf`.
///
/// GOTCHA: the second clause is how an `.ai` carrying a PDF header (normally `[design]`) is
/// claimed here before `claim_design`; see `DEFAULT_DESIGN_EXTENSIONS` in
/// `src/formats/lists/built_ins.rs`. Half is `page_of`'s answer for route/loader.
fn claim_ebook(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    let book = lists::EBOOK.claims(path, config);

    (page_of(path, config, entry) == Page::Pdf || book).then_some(PreviewType::Ebook)
}

/// `Archives`: `lists::ARCHIVE` claims the path (compound entries like `tar.gz` via
/// `archive_formats::claims_in`); painted listing, no engine.
fn claim_archives(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    lists::ARCHIVE
        .claims(path, config)
        .then_some(PreviewType::Archives)
}

/// `Peazip`: `lists::PEAZIP` claims the path (archive an engine lists).
/// ORDER: after `claim_archives`, so a name both rows claim (`gz` vs archive's `tar.gz`) is
/// `Archives`'.
fn claim_peazip(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    lists::PEAZIP
        .claims(path, config)
        .then_some(PreviewType::Peazip)
}

/// `Calibre`: `lists::CALIBRE` claims the path — book names no in-app reader opens and no
/// earlier list claims by default.
fn claim_calibre(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    lists::CALIBRE
        .claims(path, config)
        .then_some(PreviewType::Calibre)
}

/// `Document`: `lists::OFFICE` claims the path. Reader is chosen per file/machine by
/// `OfficeEngine::for_document(config, config.office_engine, config.office_fallback, path)` —
/// user settings first, then installed availability; see [`chain`].
fn claim_document(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    lists::OFFICE
        .claims(path, config)
        .then_some(PreviewType::Document)
}

/// `Libre`: `lists::LIBRE` claims the path (documents only a render engine draws).
///
/// ORDER: after `claim_document` (shared name -> `Document`) and before `claim_design`,
/// `claim_magick`, `claim_vector`. Default overlaps: `dif` (also `[ffmpeg]`; content guard
/// `spreadsheet_or_dv_stream` settles DV vs spreadsheet) and `dxf` (also `[f3d]`, below).
///
/// CONTRACT (DXF): declines (`None`) only when `claim_models` can actually claim the file —
/// `Asked::File`, `[f3d]` claims the name, f3d installed (`f3d_render::available_in`), the
/// `3D` gate open (`PreviewType::Models.enabled_in`), and `model_formats::claims_content`
/// reads it as a 3D model (`model_formats::dxf::is_3d`). Any false keeps it `Libre` (2D
/// sheet, or no viewer installed); `Asked::Name` always answers `Libre` (body not read).
fn claim_libre(
    path: &Path,
    config: &AppConfig,
    asked: Asked,
    entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    if !lists::LIBRE.claims(path, config) {
        return None;
    }

    // ORDER: `the_viewers` must mirror every condition `claim_models` needs for a DXF —
    // especially the `3D` gate (`Models.enabled_in`), since `claim_models`'s own guard only
    // checks f3d availability. If any term is false, keep the file `Libre`.
    let the_viewers = asked == Asked::File
        && lists::F3D.claims(path, config)
        && f3d_render::available_in(config)
        && PreviewType::Models.enabled_in(config)
        && model_formats::claims_content(path, entry);

    (!the_viewers).then_some(PreviewType::Libre)
}

/// `Magick`: `lists::MAGICK` claims the path — ImageMagick-only formats (`dcm`, `dcx`, `xcf`,
/// `dpx`, raw dumps, ...) no in-app reader opens. Camera raws are `[image]` names where
/// ImageMagick is the fallback reader (`chain(Images)`), NOT this claim.
/// ORDER: before `claim_design`; `mpc` shared with `[audio]` is won by `claim_audio` first.
fn claim_magick(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    lists::MAGICK
        .claims(path, config)
        .then_some(PreviewType::Magick)
}

/// `Design`: `lists::DESIGN` claims the path (`ai` without a PDF header, `psd`/`psb`,
/// `kra`/`ora`/`procreate`, `fig`/`sketch`/`xd`). Preview prefers an engine-rendered page if
/// one exists, else the in-file merged/thumbnail picture (`native_formats::design_job` ->
/// `psd_image` / `project_image` / `eps_image`).
fn claim_design(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    lists::DESIGN
        .claims(path, config)
        .then_some(PreviewType::Design)
}

/// `Vector`: `lists::VECTOR` claims the path (SVG, Windows metafiles, EPS spellings).
/// Half (`Svg` vs `Replayed`) is decided later by [`drawing_of`] name check.
fn claim_vector(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    lists::VECTOR
        .claims(path, config)
        .then_some(PreviewType::Vector)
}

/// `Text`: not a secret (`text_dont_preview_secrets` + `secret_files::is_secret_file` checked
/// first), and `lists::TEXT` extensions OR `lists::NAMES` whole names (e.g. `makefile`) OR
/// extensionless when `text_show_extensionless`. Lookup rules:
/// `src/formats/text_formats.rs::lookup_extension` (a dotfile like `.gitignore` reads as
/// extension `gitignore`) and `lookup_name` (leading dots stripped).
fn claim_text(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    if config.text_dont_preview_secrets && crate::formats::secret_files::is_secret_file(path) {
        return None;
    }
    (lists::TEXT.claims(path, config)
        || lists::NAMES.claims(path, config)
        || (config.text_show_extensionless && crate::formats::text_formats::is_extensionless(path)))
    .then_some(PreviewType::Text)
}

/// `Fonts`: `lists::FONT` claims the path (`otf,ttc,ttf,woff,woff2` by default) — the browser
/// engine draws a specimen. ORDER: before `claim_images`, so a font name a user adds to
/// `[image]` still routes here instead of to a picture decoder.
fn claim_fonts(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    lists::FONT
        .claims(path, config)
        .then_some(PreviewType::Fonts)
}

/// Which half of `PreviewType::Vector` a file is, decided by name only ([`drawing_of`]).
///
/// `Svg` (`svg`/`svgz`): WebView2 draws it. `Replayed` (`emf`/`wmf`/EPS spellings): GDI
/// replay; `src/formats/native_formats.rs::drawing_job` picks `Metafile` vs `Eps`. Shared by
/// route, loader and [`claim_images`] so a hand-edited `[image]` `svg` still routes `Vector`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Drawing {
    /// SVG document (including gzipped `svgz`), drawn by WebView2 in its own window.
    Svg,
    /// Windows metafile or encapsulated PostScript file, replayed by the GDI drawing layer into
    /// a frame this app composites.
    Replayed,
}

/// `Drawing::Svg` iff `svg_preview::is_svg_file(path)` (extension `svg`/`svgz`, case-
/// insensitive); every other `Vector` name is `Replayed`. Name-only by design: engine
/// availability is `webview_preview::draws(path)`, and the renderer has the last word on
/// whether the bytes are a valid document (see `src/readers/svg_preview.rs` module doc); a
/// non-document `.svg` is a drawing the browser refuses, never a metafile.
pub fn drawing_of(path: &Path) -> Drawing {
    if svg_preview::is_svg_file(path) {
        Drawing::Svg
    } else {
        Drawing::Replayed
    }
}

/// `Models`: `lists::F3D` claims the path, the file front passes
/// `model_formats::claims_content`, and a DXF additionally requires an installed f3d.
///
/// ORDER: name first, content second (`Asked::File` only): the list says a `.bin` is a point
/// cloud, `claims_content` says whether the bytes are a model at all. A file that fails is
/// unclaimed — nothing shown or launched (`model_formats`, `f3d_render`). `Asked::Name` skips
/// the content check (no bytes read; `content_type` already classified).
///
/// Default `DEFAULT_F3D_EXTENSIONS` is f3d's reader list minus names other default lists claim,
/// so it does not overlap default `[image]`; this claim sits before `claim_images` for
/// user-edited overlaps.
///
/// GOTCHA (shared `dxf`): `claim_libre` runs earlier and declines only when it expects this
/// claim to succeed; this claim's own DXF guard returns `None` when f3d is not installed, so a
/// DXF that reached here without a viewer stays unclaimed (normally `claim_libre` already
/// answered `Libre`).
fn claim_models(
    path: &Path,
    config: &AppConfig,
    asked: Asked,
    entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    if !lists::F3D.claims(path, config) {
        return None;
    }
    if asked == Asked::File && !model_formats::claims_content(path, entry) {
        return None;
    }
    // GOTCHA: mirror of `claim_libre`'s `the_viewers`; no `3D` gate check needed here because
    // `claim_libre` already claims a gated-off DXF as `Libre`.
    if asked == Asked::File && model_formats::is_a_dxf(path) && !f3d_render::available_in(config) {
        return None;
    }

    Some(PreviewType::Models)
}

/// `Images` (last claim), with one redirect: an `[image]` name that [`drawing_of`] calls `Svg`
/// (`svg`/`svgz` still listed in a hand-edited `[image]`) answers `Vector`, not `Images`.
///
/// Kept inside this claim rather than as a separate entry so the last position and earlier kinds
/// are untouched; uses `drawing_of(path)` (same answer loader/route use).
fn claim_images(
    path: &Path,
    config: &AppConfig,
    _asked: Asked,
    _entry: Option<&crate::formats::head::Facts>,
) -> Option<PreviewType> {
    if !lists::IMAGE.claims(path, config) {
        return None;
    }

    Some(if drawing_of(path) == Drawing::Svg {
        PreviewType::Vector
    } else {
        PreviewType::Images
    })
}

/// Reader preference order per kind (declaration only; no machine/file checks here).
///
/// Narrowed to installed, non-refused readers by
/// `src/formats/routing/readers.rs::readers_for`. Order is preference: `Images` prefers
/// `Native` then `ImageMagick`; `Document` prefers `Office` then `LibreOffice`; `Design`
/// prefers a LibreOffice page then the in-file picture (`Native`).
///
/// GOTCHA: the Office/LibreOffice pick is per document via
/// `OfficeEngine::for_document(config, config.office_engine, config.office_fallback, path)`:
/// `office_engine`/`office_fallback` are user settings; installed availability is the
/// machine's answer. Not a fixed "app if installed else engine".
pub fn chain(kind: PreviewType) -> &'static [Reader] {
    match kind {
        // Videos: FFmpeg's player preferred over the Windows media engine (`Reader::Native` =
        // `NativeJob::VideoMediaFoundation`). Actual pick is per file/machine — mpv, Hybrid
        // size rule, explicit choice + fallback — in
        // `src/ui/preview_window/video_hw.rs::{resolve_video_engine, video_route}`.
        PreviewType::Videos => &[Reader::Ffmpeg, Reader::Native],

        // Audio: prefers the Windows media engine in-process (`Reader::Native` =
        // `NativeJob::AudioMediaFoundation`) then ffplay. Actual player per file is the probe's
        // `Track.player` (`src/readers/audio_track.rs::Player`), not this order.
        PreviewType::Audio => &[Reader::Native, Reader::Ffmpeg],

        PreviewType::Ebook => &[Reader::Native],
        PreviewType::Archives => &[Reader::Native],
        PreviewType::Peazip => &[Reader::PeaZip],
        PreviewType::Calibre => &[Reader::Calibre],

        // Office app first, render engine behind it. Per-document pick honours user settings
        // `office_engine`/`office_fallback` (can choose a CLI engine/LibreOffice first); see
        // `OfficeEngine::for_document` and `src/formats/routing/readers.rs::can_answer`.
        PreviewType::Document => &[Reader::Office, Reader::LibreOffice],

        PreviewType::Libre => &[Reader::LibreOffice],
        PreviewType::Magick => &[Reader::ImageMagick],

        // Models: single engine reader — installed f3d or nothing (`f3d_render`).
        PreviewType::Models => &[Reader::F3d],

        // Design: an already-rendered LibreOffice page is preferred, else the in-file picture
        // (`native_formats::design_job`; see `load.rs::load_design_preview`).
        PreviewType::Design => &[Reader::LibreOffice, Reader::Native],

        // Vector: WebView2 for `Svg`, drawing layer for `Replayed`; the name settles which
        // (`drawing_of`; loader checks `HoverFacts::svg_document`).
        PreviewType::Vector => &[Reader::WebView2, Reader::Native],

        PreviewType::Text => &[Reader::Native],
        PreviewType::Fonts => &[Reader::WebView2],

        // Images: in-app/WIC decoders first, installed ImageMagick behind them for pictures they
        // cannot answer — e.g. `.heic`/`.jxl`/camera raw without the Windows codec extension
        // (see `src/readers/wic_image.rs`, `src/formats/magick_formats.rs`).
        PreviewType::Images => &[Reader::Native, Reader::ImageMagick],
    }
}

#[cfg(test)]
mod tests;
