//! Preview scale resolution: per-kind configured `HoverScales` + hover routing -> the
//! `PreviewScale` a preview is laid out and drawn at, plus display-room/own-pixel conversions.

use super::*;

/// Per-kind preview scales for one hover, read together from a single `AppConfig` snapshot so
/// layout/measure and the render that follows agree.
/// GOTCHA: `audio_scale` is not here — an audio card is sized separately
/// (`src/ui/preview_window/dimensions.rs::audio_box_room`,
/// `src/ui/preview_window/audio_engine.rs::current_audio_scale`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct HoverScales {
    /// `preview_scale`: for `Images` stills and `Magick`; `Percent(n)` = own-pixel share, fit
    /// variants = layout room (`scale_in_room`). `animated_scale_for` falls back to this.
    pub(super) picture: PreviewScale,
    /// `video_scale`, applied raw (no `fit_reduced`): `FitToScreen`/`FitToScreenReduced(n)` are
    /// the player's room / that room reduced to n%, `Percent(n)` is n% of the film's own pixels.
    pub(super) video: PreviewScale,
    /// `animated_scale`: alternate scale for `Images` files whose head declares a sequence
    /// (`image_is_animated`); applied only when different from `picture` (`animated_scale_for`),
    /// same percent/fit basis as `picture`.
    pub(super) animated: PreviewScale,
    /// `ebook_scale`: display-room share (`fit_reduced`) for `Ebook` (PDF page or comic plate)
    /// and `Calibre` converted-book pages.
    pub(super) ebook: PreviewScale,
    /// `document_scale`: display-room share (`fit_reduced`) for `Document` and `Libre` pages;
    /// `Document`'s workbook raster fallback instead goes through `bitmap_at_display_scale`.
    pub(super) document: PreviewScale,
    /// `font_scale`: display-room share (`fit_reduced`) for the WebView2 font specimen page.
    pub(super) font: PreviewScale,
    /// `design_scale`: display-room share (`fit_reduced`) for `Design`; preview source is the
    /// format's merged/flattened whole-document picture or an already-rendered engine page
    /// (`src/ui/preview_window/load.rs::load_design_preview`), not a file-owned pixel size.
    pub(super) design: PreviewScale,
    /// `vector_scale`: display-room share (`fit_reduced`) for `Vector` (WebView2 SVG page, or
    /// GDI-replayed metafile/EPS); both redraw at any requested box, so display room is free
    /// quality.
    pub(super) vector: PreviewScale,
    /// `model_scale`: display-room share (`fit_reduced`) for `Models`; a scene has no own size,
    /// so the nominal box `src/formats/f3d_render.rs::model_box` is scaled by this share.
    pub(super) model: PreviewScale,
}

impl HoverScales {
    /// Reads the per-kind scales from an already-held `AppConfig` snapshot; `HoverFacts::read`
    /// calls this under its single `CONFIG` lock so one hover uses one scale snapshot.
    pub(super) fn of(config: &crate::config::config::AppConfig) -> Self {
        Self {
            picture: config.preview_scale,
            video: config.video_scale,
            animated: config.animated_scale,
            ebook: config.ebook_scale,
            document: config.document_scale,
            font: config.font_scale,
            design: config.design_scale,
            vector: config.vector_scale,
            model: config.model_scale,
        }
    }
}

/// Test-only path wrapper: builds a fresh `HoverFacts::read(path)` and calls
/// `effective_preview_scale_of`.
#[cfg(test)]
pub(super) fn effective_preview_scale(path: &Path, scales: HoverScales) -> PreviewScale {
    effective_preview_scale_of(&HoverFacts::read(path), scales)
}

/// Resolves `hover`'s preview scale from its routing answer and the per-kind `scales`.
///
/// ORDER: `route.content` `Content::Kind(kind)` -> `scale_of_kind(kind)` (bytes outrank name,
/// matching `src/ui/preview_window/dimensions.rs::media_dimensions_of` and
/// `src/ui/preview_window/load_dispatch.rs::load_media`); then `is_painted_page()` -> Text rule
/// (`Percent(100)`, must stay in step with `src/ui/preview_window/layout.rs::hover_load_target`'s
/// painted box); then `video_probe_due(hover)` -> `Percent(100)` spinner wait until
/// `VideoProbed` replays layout; else `route.named.unwrap_or(PreviewType::Images)` ->
/// `scale_of_kind` (unclaimed names fall back to the picture like `load_media`'s
/// `routed_kind().is_none()` path).
///
/// CONTRACT: single answer for every road — hover layout (`src/ui/preview_window/event_loop.rs`),
/// cold pin take-up (`src/ui/preview_window/pin_install.rs::a_cold_pins_box_of`), reset size
/// (`src/ui/preview_window/pin_geometry.rs::reset_pinned_size`) and pin swap content measure
/// (`src/ui/preview_window/pin_swap.rs::pin_update_content_measured`); do not add a hover-only
/// variant (a share read two ways showed one film at two sizes hovered vs pinned, e.g.
/// `By Screen 50%`).
pub(super) fn effective_preview_scale_of(hover: &HoverFacts, scales: HoverScales) -> PreviewScale {
    // Bytes first: `Content::Kind` wins over the name, matching `media_dimensions_of` and
    // `load_media`. `Unknown`/`Foreign` fall through to the run checks and `route.named` below.
    if let crate::formats::content_type::Content::Kind(kind) = hover.route.content {
        return scale_of_kind(kind, hover, scales);
    }

    // Run/route questions before the name-kind table: painted pages (text, in-app archive
    // listing, Peazip listing, audio card) are drawn into their measured box, not rescaled;
    // a due video probe is the spinner, not a video yet. Neither is a kind-only answer.
    if hover.is_painted_page() {
        // Painted kinds take the Text rule (`Percent(100)` below); `is_painted_page` is
        // bytes/route-aware so this matches `hover_load_target`'s painted flag.
        return scale_of_kind(PreviewType::Text, hover, scales);
    }

    if video_probe_due(hover) {
        // Probe due: waiting spinner is placed at `Percent(100)` (fixed wait box, never
        // display-fitted); `VideoProbed` replays layout with the real scale.
        return PreviewScale::Percent(100);
    }

    // Name-decided kind, from the same router table (`src/formats/routing.rs::resolve`) the
    // hook, measure and loader use; unclaimed name -> `Images`, the loader's picture fallback.
    scale_of_kind(
        hover.route.named.unwrap_or(PreviewType::Images),
        hover,
        scales,
    )
}

/// Resolves the `PreviewScale` for one `PreviewType` from `scales` and `hover`'s route.
///
/// INVARIANT: the single per-kind table for both bytes-named (`Content::Kind`) and name-named
/// routing, so the same bytes resolve to the same share whichever name they arrived under.
/// `hover.probe.path()` is read only for `html_is_engine_drawn`, `office_preview::source_kind`
/// and the `Images`/`animated_scale_for` head probe.
pub(super) fn scale_of_kind(
    kind: PreviewType,
    hover: &HoverFacts,
    scales: HoverScales,
) -> PreviewScale {
    let path = hover.probe.path();
    match kind {
        // Ebook: PDF page (vector, display room is free quality) or comic plate; both use the
        // `ebook_scale` display-room share via `fit_reduced` (`Percent(<100)` ->
        // `FitToScreenReduced`, else `FitToScreen`).
        PreviewType::Ebook => fit_reduced(scales.ebook),

        // Engine-drawn HTML (`render_html` + WebView2, `html_is_engine_drawn`): the engine wraps
        // the page inside its window (nominal box `src/ui/preview_window/video_hw.rs::html_page_box`),
        // so it follows the document display-room share, not the app-painted text rule below.
        PreviewType::Text if html_is_engine_drawn(path) => fit_reduced(scales.document),

        // App-painted kinds (`Text`, in-app `Archives`, `Peazip` listing, `Audio` card): drawn
        // into the box layout measured — text glyph size is fixed to screen height and its box
        // is measured in `text_scale`'s room (`src/ui/preview_window/dimensions.rs::text_box_room`),
        // listings/cards measure their own box — so no second scale here: `Percent(100)`.
        PreviewType::Text | PreviewType::Archives | PreviewType::Peazip | PreviewType::Audio => {
            PreviewScale::Percent(100)
        }

        // Document: a page (exported by the owning Office app or drawn by an installed engine)
        // takes the display-room share `document_scale` via `fit_reduced`. Fallbacks:
        // `SourceKind::Raster` (workbook picture, `may_be_enlarged() == false`) goes through
        // `bitmap_at_display_scale` (own-pixel share); `SourceKind::None` (page on the way) is
        // the spinner's `Percent(100)`.
        PreviewType::Document => match office_preview::source_kind(path) {
            office_preview::SourceKind::None => PreviewScale::Percent(100),
            source if source.may_be_enlarged() => fit_reduced(scales.document),
            _ => bitmap_at_display_scale(scales.document),
        },

        // Libre: engine-drawn page (`libreoffice_render`), same display-room `document_scale`
        // share via `fit_reduced` as a Document page.
        PreviewType::Libre => fit_reduced(scales.document),

        // Magick: ImageMagick returns a PNG bitmap with its own pixel size (what the engine
        // wrote), so it takes `picture`'s own-pixel share, not display room — same share an
        // `Images` still picture gets, whether the raw was named by bytes or by extension.
        PreviewType::Magick => scales.picture,

        // Calibre: converted book is a PDF page, so the `ebook_scale` display-room share via
        // `fit_reduced` — same setting as Ebook.
        PreviewType::Calibre => fit_reduced(scales.ebook),

        // Design: merged/flattened whole-document picture or an already-rendered engine page
        // (`src/ui/preview_window/load.rs::load_design_preview`), so display-room share via
        // `fit_reduced(scales.design)`.
        PreviewType::Design => fit_reduced(scales.design),

        // Models: f3d draws a scene into any box; nominal 1280x800 box
        // (`src/formats/f3d_render.rs::model_box`) scaled by `model_scale` display-room share
        // (`fit_reduced`). No file-owned pixel size.
        PreviewType::Models => fit_reduced(scales.model),

        // Vector: SVG page in WebView2 or GDI-replayed metafile/EPS — both redraw at any
        // requested box, so display-room share via `fit_reduced(scales.vector)`.
        PreviewType::Vector => fit_reduced(scales.vector),

        // Fonts: WebView2 specimen page; glyphs are sized from the window the engine draws, so
        // display-room share via `fit_reduced(scales.font)`.
        PreviewType::Fonts => fit_reduced(scales.font),

        // Videos: probe due -> spinner `Percent(100)`; else `scales.video` raw (no `fit_reduced`).
        // `FitToScreen`/`FitToScreenReduced(n)` = player's display room / reduced to n%;
        // `Percent(n)` = n% of the film's own pixels (`By Own Size`).
        PreviewType::Videos => {
            if video_probe_due(hover) {
                PreviewScale::Percent(100)
            } else {
                scales.video
            }
        }

        // Images: `animated_scale_for` returns `Some(animated)` only for a multi-frame sequence
        // when `animated != picture`, else `None` -> `picture` (percent own-pixel or fit room).
        // Only this arm can probe the file head (`image_is_animated`); other kinds never reach it.
        PreviewType::Images => animated_scale_for(path, scales).unwrap_or(scales.picture),
    }
}

/// Animated picture scale override: `Some(scales.animated)` when `path` declares an animation
/// (`image_is_animated`) and `animated != picture`; else `None` (caller falls back to `picture`).
///
/// WHY early return on equal scales: default config has both at `Percent(100)`
/// (`DEFAULT_PREVIEW_SCALE`, `DEFAULT_ANIMATED_SCALE`), so the common case reads no head. Only a
/// differing `animated_scale` pays for the head probe, which reads structure headers, not pixels.
pub(super) fn animated_scale_for(path: &Path, scales: HoverScales) -> Option<PreviewScale> {
    if scales.animated == scales.picture {
        return None;
    }

    image_is_animated(path).then_some(scales.animated)
}

/// Whether `path`'s head declares a sequence in time (`PictureNature::moves`): multi-frame
/// GIF/APNG/WebP, HEIF/AVIF sequence, animated JPEG XL, or MNG (unplayable app-side, drawn as
/// its first frame by the `[magick]` engine). Paged stills (multi-IFD TIFF, multi-image ICO/CUR)
/// and single-frame files are `false`.
///
/// CONTRACT: bytes-based, no pixel decode; name cannot decide (still `.gif` vs animated `.png`).
/// Reads `src/formats/head.rs::picture_nature` (cached `HEADS` keyed path+mtime+len; header walks
/// may seek past the head window). The router/content probe already holds that head for a hover.
pub(super) fn image_is_animated(path: &Path) -> bool {
    crate::formats::head::picture_nature(path).is_some_and(|nature| nature.moves)
}

/// Converts a display-room `PreviewScale` into the own-pixel share a bitmap follows.
///
/// CONTRACT: `FitToScreen` -> `Percent(100)`; `Percent(n)` and `FitToScreenReduced(n)` ->
/// `Percent(n)`. UNIT: percent of the bitmap's own pixels; `scale_in_room` still caps the
/// resulting `Percent(n)` at the layout fit, so an oversized bitmap shrinks to the room and
/// `n > 100` can enlarge only up to that fit. WHY: display room is not free quality for a
/// bitmap (enlarging stretches pixels); used by `scale_of_kind`'s `Document` raster fallback.
pub(super) fn bitmap_at_display_scale(display_scale: PreviewScale) -> PreviewScale {
    match display_scale {
        PreviewScale::Percent(percent) | PreviewScale::FitToScreenReduced(percent) => {
            PreviewScale::Percent(percent)
        }
        PreviewScale::FitToScreen => PreviewScale::Percent(100),
    }
}

/// Normalizes a configured scale for a display-room kind (page, drawing, document, font, model).
///
/// CONTRACT: `Percent(n)` with `n < 100` -> `FitToScreenReduced(n)`; an existing
/// `FitToScreenReduced(n)` is returned unchanged; `Percent(n >= 100)` and `FitToScreen` ->
/// `FitToScreen`. UNIT: `n` percent of display room; `scale_in_room` multiplies the fit by
/// `n / 100` for `FitToScreenReduced`.
/// WHY: these kinds are redrawn at any box, so fit-to-screen is the baseline; a sub-100 percent
/// reduces that room instead of being ignored, while >= 100 already means the whole room. Keeping
/// an existing reduced fit stops a `screen N` config value being turned back into full room.
pub(super) fn fit_reduced(preview_scale: PreviewScale) -> PreviewScale {
    match preview_scale {
        PreviewScale::Percent(percent) if percent < 100 => {
            PreviewScale::FitToScreenReduced(percent)
        }
        PreviewScale::FitToScreenReduced(_) => preview_scale,
        _ => PreviewScale::FitToScreen,
    }
}
