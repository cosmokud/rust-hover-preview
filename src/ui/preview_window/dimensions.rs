//! Preview dimension queries: per-kind file boxes, the room a preview fits into, and the
//! wait boxes placed while a measure, probe or engine page is pending.

use super::*;
use crate::text::text_paint::TextMetrics;

/// Source size of a design document's preview picture, in layout units.
///
/// ORDER (first matching reader answers, even with `None`):
/// `src/engines/libreoffice_render.rs::rendered_page` present ->
/// `src/readers/pdf_preview.rs::page_dimensions`; `is_psd_file` ->
/// `src/readers/psd_image.rs::dimensions` (PSD/PSB merged image); else
/// `src/readers/project_image.rs::dimensions` (zip preview member: Krita, OpenRaster, Procreate)
/// -> `src/readers/eps_image.rs::dimensions` (embedded EPS preview of a local `.ai` saved without
/// PDF compatibility; a `.ai` with a PDF header routes Ebook first,
/// `src/formats/routing.rs::claim_ebook`).
///
/// CONTRACT: `None` when no reader answers; the design preview is dropped rather than drawn from
/// another format. GOTCHA: `.cdr` is not a design document (RIFF CorelDRAW routes to `[libre]`;
/// `src/formats/lists/built_ins.rs::DEFAULT_DESIGN_EXTENSIONS`).
pub(super) fn design_dimensions(path: &Path) -> Option<(u32, u32)> {
    // The already-rendered engine page comes first: it is the document rendered at preview
    // size, not a smaller picture the application embedded. Nothing is requested from the
    // engine here; an undrawn page is the preview loop's to ask for.
    if let Some(page) = libreoffice_render::rendered_page(path) {
        return pdf_preview::page_dimensions(&page);
    }

    if psd_image::is_psd_file(path) {
        return psd_image::dimensions(path);
    }

    project_image::dimensions(path).or_else(|| eps_image::dimensions(path))
}

/// Box a design document is placed at, measured off the preview thread (`MeasureScope::File`,
/// wait `(WAITING_BOX, WAITING_BOX)`; see `src/ui/preview_window/hover_facts.rs::measured_off_the_tick`).
///
/// XREF: measure is `design_dimensions`, also called synchronously for the source size by
/// `src/ui/preview_window/load.rs::load_design_preview` and
/// `src/ui/preview_window/custom_preview.rs::base_size`, which need an answer now.
pub(super) fn design_box(path: &Path) -> Option<(u32, u32)> {
    let source = path.to_path_buf();

    measured_off_the_tick(
        path,
        MeasureScope::File,
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        move || design_dimensions(&source),
    )
}

/// Box a comic is placed at: the first plate's own size, or `None` for a container with no plate
/// (layout drops the hover: no preview, no engine started).
///
/// Ebook kind has two halves: PDF (`pdf_page_box`, page 1 size from the PDF engine) and comic
/// (`comic_box`, name-routed via `previewed_as(Ebook)`). The plate lives inside the container,
/// so the read costs a walk of the archive table of contents plus a read of the named plate
/// (`src/readers/comic_preview.rs::dimensions`, memoized per path+mtime+len) and runs off the
/// preview thread (`measured_off_the_tick`, `MeasureScope::File`); the hover is laid out as the
/// wait and replayed when the answer lands.
pub(super) fn comic_box(path: &Path) -> Option<(u32, u32)> {
    let source = path.to_path_buf();

    measured_off_the_tick(
        path,
        MeasureScope::File,
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        move || comic_preview::dimensions(&source),
    )
}

/// Size a vector drawing asks to be shown at: an `.eps` embedded preview or a metafile's declared
/// extent. ORDER: `metafile_image::is_metafile_name` asks `metafile_image::dimensions` first,
/// else `eps_image::dimensions` first; the other reader is the fallback (mirrors
/// `src/ui/preview_window/load.rs::load_vector_preview`).
pub(super) fn vector_dimensions(path: &Path) -> Option<(u32, u32)> {
    if metafile_image::is_metafile_name(path) {
        return metafile_image::dimensions(path).or_else(|| eps_image::dimensions(path));
    }

    eps_image::dimensions(path).or_else(|| metafile_image::dimensions(path))
}

/// Box a video hover is placed at, from the probe cache only (the probe's external processes,
/// `src/ui/preview_window/video_probe.rs::probe_video_geometry`, must not run on the preview
/// thread).
///
/// ORDER/CONTRACT: `Measured(geometry)` -> `(width, height)` (displayed shape, crop applied);
/// `Unmeasurable` -> `(1920, 1080)` 16:9 fallback for `VideoRoute::Ffplay | VideoRoute::Mpv`,
/// `None` for `VideoRoute::MediaEngine | VideoRoute::NoPreview` (nothing to draw: engine declined
/// or no player takes the file); cache `None` (unprobed) -> `(WAITING_BOX, WAITING_BOX)` (hover is
/// the wait for the probe and replays on `VideoProbed`; see `video_probe_due`).
pub(super) fn video_box(path: &Path) -> Option<(u32, u32)> {
    match cached_video_geometry(path) {
        Some(ProbedGeometry::Measured(geometry)) => Some((geometry.width, geometry.height)),
        Some(ProbedGeometry::Unmeasurable) => match video_route(path) {
            VideoRoute::Ffplay | VideoRoute::Mpv => Some((1920, 1080)),
            // No preview: `MediaEngine` did not open the file (its probe header failed too), and
            // `NoPreview` has no installed player for it. `None` lets layout drop the hover rather
            // than place a box nothing would be drawn into.
            VideoRoute::MediaEngine | VideoRoute::NoPreview => None,
        },
        // Not probed yet: the wait box until the probe answers and the hover replays.
        None => Some((office_preview::WAITING_BOX, office_preview::WAITING_BOX)),
    }
}

/// Picture a video preview draws from: displayed size plus the probe's crop (raw-frame pixels).
///
/// CONTRACT: `Measured(geometry)` -> `video_player::Picture` with `width/height` = displayed
/// shape and `crop` wrapped in `video_player::Crop` (carries `frame_width/frame_height`, so
/// `video_player::source_rect` normalizes over the raw frame); any other cache state (unprobed or
/// `Unmeasurable`) -> `(width, height)` with no crop, i.e. the caller's box as the picture
/// (nothing for either side to scale).
///
/// Both players get it in their own terms: FFmpeg's player via the `vf` chain in pixels
/// (`src/ui/preview_window/video_playback.rs::the_video_chain`), the media engine via
/// `source_rect` as a normalized fraction. `scales_here` compares the box against the picture: a
/// box larger by `ENLARGEMENT_WORTH_RESAMPLING` (> 2%) on either axis -> this side resamples,
/// else the engine fills the box (`src/readers/video_player/playback.rs::play`).
///
/// WHY cache read only: called on the preview thread. The box is placed at the picture's
/// displayed shape (`video_box` reads the same `geometry.width/height`), so ordinary previews
/// fill their own edges; only a later-reshaped pin box is padded with `BORDER` (opaque black).
pub(super) fn probed_picture(path: &Path, width: u32, height: u32) -> video_player::Picture {
    match cached_video_geometry(path) {
        Some(ProbedGeometry::Measured(geometry)) => video_player::Picture {
            width: geometry.width,
            height: geometry.height,
            crop: geometry.crop.map(|crop| video_player::Crop {
                x: crop.x,
                y: crop.y,
                width: crop.width,
                height: crop.height,
                frame_width: geometry.frame_width,
                frame_height: geometry.frame_height,
            }),
        },
        _ => video_player::Picture {
            width,
            height,
            crop: None,
        },
    }
}

/// Playback length in seconds from the cached geometry, or `None` when unprobed/unmeasurable or
/// the container states no duration (transport bar has no total to draw a playhead against).
///
/// CONTRACT: cache read only. Filled by the probe's header pass: media-stack
/// `video_player::header` first on the native and mpv routes (mpv falls back to `ffprobe`),
/// `ffprobe` first on the FFmpeg route (falls back to the media stack), so mpv/native films have
/// a length even with no FFmpeg installed (see `video_probe::probe_video_geometry`).
pub(super) fn video_duration(path: &Path) -> Option<f64> {
    match cached_video_geometry(path) {
        Some(ProbedGeometry::Measured(geometry)) => geometry.duration,
        _ => None,
    }
}

/// Sidecar subtitle file found beside the film by the probe, from the cached geometry; `None`
/// when unprobed/unmeasurable, when the probe did not search (Subtitles switch off; `Native`/`Mpv`
/// arms leave it `None`; mpv finds its own sidecars), or when the folder holds none.
///
/// WHY cached: finding it is a `read_dir` of the film's folder (`video_launch::sidecar_for`), done
/// once per file version on the FFmpeg-route probe thread so seek/subtitle/end/engine/sound
/// relaunches on the preview thread never walk the folder (`video_probe::probe_video_geometry`).
///
/// `#[cfg(test)]` accessor only: the launch reads `VideoGeometry::sidecar` off the `measured`
/// geometry it already holds (`video_playback::start_video_playback_where`); this named reader
/// exists for the tests (`src/ui/preview_window/tests/video_hold.rs`).
#[cfg(test)]
pub(super) fn video_sidecar(path: &Path) -> Option<PathBuf> {
    match cached_video_geometry(path) {
        Some(ProbedGeometry::Measured(geometry)) => geometry.sidecar,
        _ => None,
    }
}

/// Subtitle stream count and player-default first track from the cached geometry; zero streams
/// when the file is unprobed/unmeasurable or the `Preview Settings → Video → Subtitles` switch is
/// off (`src/ui/preview_window/video_probe.rs::subtitles_wanted`).
///
/// CONTRACT: the switch is applied here as well as in the probe (which zeroes the cached
/// `subtitles` and codec lists when off), because callers such as the pin transport ask this
/// directly (`pin_playback::step_pinned_subtitle`, `pin_install.rs`, `video_playback.rs`). Zero
/// streams makes
/// `SubtitleStreams::chosen()` return `None`, so `video_launch::subtitle_filter` names no copied
/// track and no track is guessed for a file whose header was never read; the probe replay
/// re-seeds it when the answer lands (`PinTransport::subtitle`).
pub(super) fn video_subtitles(path: &Path) -> SubtitleStreams {
    if !subtitles_wanted() {
        return SubtitleStreams { count: 0, first: 0 };
    }

    match cached_video_geometry(path) {
        Some(ProbedGeometry::Measured(geometry)) => geometry.subtitles,
        _ => SubtitleStreams { count: 0, first: 0 },
    }
}

/// Whether the cached geometry holds extracted subtitle copies (`VideoGeometry::derived.is_some()`):
/// `false` when the Subtitles switch is off, the file is unprobed/unmeasurable, or
/// `subtitle_files::resolve` found no finished drawable copy.
///
/// Asked by the pin's adopted-player path (`pin_playback::reload_adopted_subtitles`, run after
/// `pin_install::take_up_pinned_window_with_facts` adopts a hover player as it stands): a player
/// begun before the copy landed would draw on without subtitles, so the take-up hands the copy
/// over (mpv) or preloads it for the next relaunch (FFmpeg). A film no probe answered for is
/// `false` on the same terms as `video_subtitles`.
pub(super) fn video_copy_ready(path: &Path) -> bool {
    if !subtitles_wanted() {
        return false;
    }

    match cached_video_geometry(path) {
        Some(ProbedGeometry::Measured(geometry)) => geometry.derived.is_some(),
        _ => false,
    }
}

/// Copied subtitle file for `track`, falling back to track index 0 when `track` is `None` or out
/// of range, provided the file is on disk; `None` when unprobed/unmeasurable, no copy resolved,
/// or the file is gone.
///
/// Same selection rule as `video_launch::subtitle_filter` (which names the file in a launch
/// filtergraph). This is the runtime handoff to an already-running player: mpv gets it as a
/// subtitle file of its own (`pin_playback::add_the_subtitles_to_the_player` ->
/// `mpv_ipc::add_subtitles`). A missing file must answer `None`, never a path a player would
/// fail to open.
pub(super) fn video_subtitle_copy(path: &Path, track: Option<usize>) -> Option<PathBuf> {
    let Some(ProbedGeometry::Measured(geometry)) = cached_video_geometry(path) else {
        return None;
    };
    let derived = geometry.derived?;
    let track = track
        .filter(|track| *track < derived.tracks.len())
        .unwrap_or(0);
    derived
        .track(track)
        .filter(|track_file| track_file.is_file())
        .map(Path::to_path_buf)
}

/// Whether this hover is a video the probe has not answered for yet: `is_video()` and no cached
/// geometry (`Measured` and `Unmeasurable` both count as answered).
///
/// Such a hover has no shape to be laid out as a video, so it is laid out as the wait and replayed
/// when `PreviewMessage::VideoProbed` lands
/// (`src/ui/preview_window/requests.rs::spawn_video_probe`; the `Show`/`ShowKeyboard` arms set
/// `show_video_probe` from `video_probe_due(&hover)`).
pub(super) fn video_probe_due(hover: &HoverFacts) -> bool {
    hover.is_video() && cached_video_geometry(hover.probe.path()).is_none()
}

/// Box a PDF page asks for, measured off the preview thread (`MeasureScope::File`, wait
/// `(WAITING_BOX, WAITING_BOX)`): `pdf_preview::page_dimensions` opens the document through the
/// PDF engine to read page 1's size (cached per path+version, `None` cached too). The hover waits
/// on the measure and replays when the answer lands (`measured_off_the_tick`).
pub(super) fn pdf_page_box(path: &Path) -> Option<(u32, u32)> {
    let source = path.to_path_buf();

    measured_off_the_tick(
        path,
        MeasureScope::File,
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        move || pdf_preview::page_dimensions(&source),
    )
}

/// Box an SVG document asks for, measured off the preview thread (`MeasureScope::File`, wait
/// `(WAITING_BOX, WAITING_BOX)`): `src/readers/svg_preview.rs::measure` reads and parses the
/// document whole under the decode budget. UNIT: whole CSS px; CONTRACT: absolute `width`/`height`
/// -> `viewBox` -> 300x150 default viewport.
pub(super) fn svg_box(path: &Path) -> Option<(u32, u32)> {
    let source = path.to_path_buf();

    measured_off_the_tick(
        path,
        MeasureScope::File,
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        move || svg_preview::measure(&source),
    )
}

/// Box a font specimen is drawn in, measured off the preview thread (`MeasureScope::File`, wait
/// `(WAITING_BOX, WAITING_BOX)`): `src/readers/font_preview/specimen.rs::probe` reads the file
/// whole (memoized per path/version/face, `None` cached); `Some` -> `(SPECIMEN_WIDTH,
/// SPECIMEN_HEIGHT)` = 1500x1000, `None` (not a font) -> no box. Fixed box because a font holds
/// outlines and names no size.
pub(super) fn font_box(path: &Path) -> Option<(u32, u32)> {
    let source = path.to_path_buf();

    measured_off_the_tick(
        path,
        MeasureScope::File,
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        move || {
            font_preview::probe(&source)
                .map(|_| (font_preview::SPECIMEN_WIDTH, font_preview::SPECIMEN_HEIGHT))
        },
    )
}

/// Box a vector drawing asks for, measured off the preview thread (`MeasureScope::File`, wait
/// `(WAITING_BOX, WAITING_BOX)`): `vector_dimensions`. A metafile's extent comes from the whole
/// file (`src/readers/metafile_image.rs::dimensions` -> `read_within_budget`); an `.eps` from its
/// embedded preview.
pub(super) fn vector_box(path: &Path) -> Option<(u32, u32)> {
    let source = path.to_path_buf();

    measured_off_the_tick(
        path,
        MeasureScope::File,
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        move || vector_dimensions(&source),
    )
}

/// Box an archive listing asks for, measured off the preview thread in `MeasureScope::Room`
/// (wait `(WAITING_BOX, WAITING_BOX)`): walking a zip table of contents or inflating a `.tar.gz`
/// can be felt, so the hover waits on the measure (`measured_off_the_tick`).
///
/// In-app archive kinds only (`Archives`). An engine-listed archive goes through `peazip_box` ->
/// `archive_box`: its listing is produced by the engine and remembered in
/// `archive_listing::LISTINGS`, so the measure reads memory rather than the archive.
pub(super) fn archive_box_off_the_tick(
    path: &Path,
    bounds: ScreenBounds,
    dpi: u32,
    screen_height: u32,
) -> Option<(u32, u32)> {
    let source = path.to_path_buf();
    let cap_width = (bounds.right - bounds.left).max(1) as u32;
    let cap_height = bounds.height().max(1) as u32;
    let options = current_archive_options();

    measured_off_the_tick(
        path,
        MeasureScope::Room {
            cap_width,
            cap_height,
            dpi,
            screen_height,
            theme: options.theme,
            font_scale_percent: options.font_scale_percent,
        },
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        move || archive_preview::measure(&source, cap_width, cap_height, screen_height, options),
    )
}

/// Box a sound's card asks for, and the probe that fills it, both run off the preview thread
/// (`MeasureScope::Room`, wait = the Audio Scaling room `(room.width, room.height)` so the spinner
/// already stands at the card's size and does not jump when the answer lands).
///
/// ORDER in the measure closure: `audio_track::ask` (source reader for the media engine, `ffprobe`
/// for FFmpeg; a file neither can play yields no card -> `None`), then `audio_card` (hover card,
/// no chrome) and `audio_preview::measure` over the `audio_box_room` room at the share's font
/// percent (`current_audio_options`).
/// XREF: `src/readers/audio_track.rs::ask`, `src/text/audio_preview/card.rs::measure`.
pub(super) fn audio_box(
    path: &Path,
    bounds: ScreenBounds,
    dpi: u32,
    screen_height: u32,
) -> Option<(u32, u32)> {
    let source = path.to_path_buf();
    let room = audio_box_room(bounds, current_audio_scale(), dpi);
    let options = current_audio_options();

    measured_off_the_tick(
        path,
        MeasureScope::Room {
            cap_width: room.width,
            cap_height: room.height,
            dpi,
            screen_height,
            theme: options.theme,
            font_scale_percent: options.font_scale_percent,
        },
        (room.width, room.height),
        move || {
            // Ask for the file's track once per path+version+room scope: `audio_track::ask` checks
            // the run memo (`PROBED`) then the disk entry, else runs `probe_audio_track`. Only a
            // `Track` is memoized (memory + disk); an empty probe result is stored at neither
            // level, so it re-probes when the room scope changes or the held box is gone.
            audio_track::ask(&source, || probe_audio_track(&source));

            // `None` elapsed/duration/offsets: the card a *hover* is measured with; a hover's
            // window takes no input (see `audio_engine::audio_card`).
            let card = audio_card(&source, None, None, 0, 0, None)?;
            audio_preview::measure(&card, room.width, room.height, dpi, options)
        },
    )
}

/// File-derived box for one of a hover's kinds, from an answer the caller already holds: the
/// per-kind chain called at the end of `media_dimensions_of` (`media_dimensions` is the same
/// query for a caller with no hover).
///
/// The content match at the top is defensive for a direct caller: `media_dimensions_of` has
/// already returned for `Content::Kind`. WHY `&HoverFacts`: reuses the single `route`/`probe`
/// read instead of re-reading directory entries or config per question
/// (see `src/ui/preview_window/hover_facts.rs::HoverFacts`).
pub(super) fn get_media_dimensions_of(hover: &HoverFacts, path: &Path) -> Option<(u32, u32)> {
    // Content verdict outranks the name: bytes that name a kind take that kind's box; bytes that
    // name no previewable format (`Content::Foreign`) are placed nowhere (`None`); `Content::Unknown`
    // falls through to the name chain below (see `src/formats/content_type.rs`).
    match hover.route.content {
        crate::formats::content_type::Content::Kind(kind) => {
            return media_dimensions_of_kind(kind, path)
        }
        crate::formats::content_type::Content::Foreign => return None,
        crate::formats::content_type::Content::Unknown => {}
    }

    if hover.is_video() {
        return video_box(path);
    }

    // Model routed by name (`Content::Unknown`, e.g. binary `.stl` whose bytes name no kind):
    // `hover.is_a_model()` = route.named == Models && the `3D` gate on. Uses the hover's answer so
    // `dxf` follows `routing::claim_libre` (viewer only for 3D geometry with f3d available;
    // otherwise the 2D sheet is `Libre` and measured by `libre_box`).
    if hover.is_a_model() {
        return media_dimensions_of_kind(PreviewType::Models, path);
    }

    // PDF (`is_pdf_preview` = PDF name/list or `.ai` with PDF header, plus Ebook gate): page 1
    // size via `pdf_page_box`; unreadable PDF -> `None` (preview dropped, never guessed).
    if pdf_preview::is_pdf_preview(path) {
        return pdf_page_box(path);
    }

    // Comic: the other half of Ebook (PDF was handled above), told apart by `routing::page_of`.
    // `comic_box` = first plate size; `None` for a container with no plate (layout drops hover).
    if previewed_as(path, PreviewType::Ebook) {
        return comic_box(path);
    }

    // Office document: `src/readers/office_preview.rs::measure` ORDER = reusable Office kept page
    // -> engine-beside page -> `(WAITING_BOX, WAITING_BOX)` while the Document gate is on -> `None`
    // (nothing to show and nothing on the way; preview dropped).
    if previewed_as(path, PreviewType::Document) {
        return office_preview::measure(path);
    }

    // Render-engine document: `libre_box` measures an already-rendered page, else waits while one
    // is due, else `None` (engine missing or refused). Nothing is launched or waited on here; a
    // launch on the preview thread would hold tray/pointer for the engine's whole runtime
    // (`src/ui/preview_window/engine_render.rs::libre_render_is_due` requests it).
    //
    // ORDER matches `src/formats/routing.rs::CLAIMS`: after `claim_document`, before
    // `claim_magick`/`claim_design`/`claim_vector`. Shared names resolve by claim order (`dif`:
    // DV bytes -> Videos, text head -> Libre; `dxf`: `claim_libre` keeps 2D sheets and yields 3D
    // models to `claim_models`).
    if previewed_as(path, PreviewType::Libre) {
        return libre_box(path);
    }

    // ImageMagick-only list names (`[magick]`: dcm, dcx, xcf, dpx, raw dumps, ...): `magick_box`
    // measures the picture the engine developed, else waits while one is due. Camera raws are
    // `[image]` names and reach `magick_box` through the Images arm below, not this one
    // (`src/formats/routing.rs::claim_magick`).
    if previewed_as(path, PreviewType::Magick) {
        return magick_box(path);
    }

    // Calibre ebook (`[calibre]` list + shared `ebook_preview_enabled` gate): `calibre_box`
    // measures the converted page, else waits while one is due.
    // GOTCHA: routing `CLAIMS` checks `claim_calibre` before `claim_document`/`claim_libre`/
    // `claim_magick`, while this chain checks them before Calibre; only a user-edited list overlap
    // can route one kind and measure another.
    if previewed_as(path, PreviewType::Calibre) {
        return calibre_box(path);
    }

    // Design document: `design_box` measures the preview picture (`design_dimensions`); `None`
    // when no reader answers, so the preview is dropped rather than left as a box nothing draws
    // into.
    //
    // Asked before Vector/Fonts because `routing::CLAIMS` asks `claim_design` before
    // `claim_vector`/`claim_fonts`: a name in `[design]` and `[vector]`/`[font]` is a design
    // document, and the later readers would report a box for the wrong kind/gate.
    if previewed_as(path, PreviewType::Design) {
        return design_box(path);
    }

    // SVG document (`svg_preview::is_svg_file` = svg/svgz name gate), asked ahead of `vector_box`
    // (the `[vector]` list shares svg with metafiles/EPS spellings, whose readers would return
    // `None`) and ahead of the `Images` gate (a hand-edited `[image]` svg routes to `Vector` in
    // `routing::claim_images`; the gate for an SVG is `Vector`'s, not `Images`'s). `can_draw()` =
    // WebView2 runtime available and not stood down after a failed start; switched-off kind or
    // missing engine -> `None`, so layout drops the preview and no file read is spent.
    if svg_preview::is_svg_file(path) {
        if !PreviewType::Vector.enabled() {
            return None;
        }

        // The browser engine draws a document: no runtime, or a runtime stood down after a start
        // failure (`src/engines/webview_preview/api.rs::can_draw`), means no document preview at
        // all. `None` keeps the hover from opening a box nothing would be drawn into and costs no
        // file read.
        if !webview_preview::can_draw() {
            return None;
        }

        return svg_box(path);
    }

    // Replayed vector drawing: extent of the records the file holds (`vector_box` ->
    // `vector_dimensions`).
    if previewed_as(path, PreviewType::Vector) {
        return vector_box(path);
    }

    // Font (`[font]` list + Fonts gate): fixed specimen box (`font_box`), needs the browser engine
    // (`can_draw`). `font_scale` (default 50%) narrows that box to a share of the display
    // (`preview_scale::scale_of_kind` Fonts). A file that parses as no font answers `None` ->
    // preview dropped rather than another font's glyphs.
    if previewed_as(path, PreviewType::Fonts) {
        if !webview_preview::can_draw() {
            return None;
        }

        return font_box(path);
    }

    // Everything left is a picture: the `Images` gate (shared by `Magick` in `enabled_in`) decides.
    if !PreviewType::Images.enabled() {
        return None;
    }

    // In-app/WIC readers first (`picture_box`, off-thread measure; first call returns the waiting
    // box); only once its held measure is `None` does `magick_box` run — e.g. camera raw without
    // a codec, `.heic` without HEIF extension (`media_dimensions_of_kind(Images)` uses the same
    // fallback).
    picture_box(path).or_else(|| magick_box(path))
}

/// File-derived box for a kind decided without the name chain: content-classified kinds
/// (`Content::Kind`) and `HoverFacts::is_a_model`.
///
/// CONTRACT: `None` when `kind.enabled()` is off; otherwise the same reader call the chain arm
/// for `kind` uses. Room-dependent kinds (Text painted by this app, Archives, Peazip, Audio) are
/// measured in `media_dimensions_of` (bounds/dpi/screen_height needed); here Text answers only
/// `html_page_box()` for engine-drawn HTML, else `None`.
pub(super) fn media_dimensions_of_kind(kind: PreviewType, path: &Path) -> Option<(u32, u32)> {
    if !kind.enabled() {
        return None;
    }

    match kind {
        PreviewType::Videos => video_box(path),
        // Room-dependent: measured in `media_dimensions_of` -> `audio_box` (needs bounds/dpi); no
        // file-derived box.
        PreviewType::Audio => None,
        PreviewType::Ebook => pdf_page_box(path),
        PreviewType::Archives | PreviewType::Peazip => None,
        // Engine-drawn HTML gets this app's nominal page box; app-painted text has no
        // file-derived box and is measured in `media_dimensions_of` -> `text_box`.
        PreviewType::Text => html_is_engine_drawn(path).then(html_page_box),
        PreviewType::Document => office_preview::measure(path),
        PreviewType::Libre => libre_box(path),
        PreviewType::Magick => magick_box(path),
        PreviewType::Calibre => calibre_box(path),
        PreviewType::Design => design_box(path),
        PreviewType::Vector => {
            if svg_preview::is_svg_file(path) {
                webview_preview::can_draw().then(|| svg_box(path)).flatten()
            } else {
                vector_box(path)
            }
        }
        PreviewType::Fonts => webview_preview::can_draw()
            .then(|| font_box(path))
            .flatten(),
        PreviewType::Images => picture_box(path).or_else(|| magick_box(path)),
        // Model: no file size of its own; f3d draws whatever box it is asked for, so layout gets
        // `src/formats/f3d_render.rs::model_box` (1280x800) scaled by `model_scale`
        // (`preview_scale::scale_of_kind`). No f3d -> `None` (shows nothing rather than a box
        // nothing would draw into).
        PreviewType::Models => f3d_render::available().then(f3d_render::model_box),
    }
}

/// Box a render-engine document is placed at. ORDER: `libreoffice_render::available()` false ->
/// `None`; an already-rendered page (`rendered_page`: usable `%PDF-` page or whole-document
/// artifact) -> `pdf_preview::page_dimensions` (unreadable page -> `None`); `refused(path)` ->
/// `None` (engine declined this version); else `(WAITING_BOX, WAITING_BOX)` while a page is due.
pub(super) fn libre_box(path: &Path) -> Option<(u32, u32)> {
    if !libreoffice_render::available() {
        // No engine installed: `[libre]` names have no in-app reader, so no preview. (An old
        // CorelDRAW `.cdr` thumbnail is deliberately not read; see `DEFAULT_DESIGN_EXTENSIONS` in
        // `src/formats/lists/built_ins.rs`.)
        return None;
    }

    if let Some(page) = libreoffice_render::rendered_page(path) {
        return pdf_preview::page_dimensions(&page);
    }

    // A document the engine has already turned down is not one to wait for.
    if libreoffice_render::refused(path) {
        return None;
    }

    Some((office_preview::WAITING_BOX, office_preview::WAITING_BOX))
}

/// Box a Calibre-converted book is placed at; same shape as `libre_box`. ORDER:
/// `calibre_render::available()` false -> `None`; already-converted page (`rendered_page`) ->
/// `pdf_preview::book_page(&page)` -> its `size` (first non-flat opening page, `None` if
/// unreadable); `refused(path)` -> `None`; else `(WAITING_BOX, WAITING_BOX)` while a page is due.
///
/// Nothing is converted here: the loop requests the page once there is a hover to ask for it
/// (`src/ui/preview_window/engine_render.rs::request_calibre_render`).
pub(super) fn calibre_box(path: &Path) -> Option<(u32, u32)> {
    if !calibre_render::available() {
        // No engine installed: `[calibre]` names have no in-app reader, so no preview.
        return None;
    }

    if let Some(page) = calibre_render::rendered_page(path) {
        return pdf_preview::book_page(&page).map(|book| book.size);
    }

    // A book the engine has already turned down is not one to wait for.
    if calibre_render::refused(path) {
        return None;
    }

    Some((office_preview::WAITING_BOX, office_preview::WAITING_BOX))
}

/// Box an ImageMagick-developed picture is placed at. ORDER: `imagemagick_render::available()`
/// false -> `None`; developed picture (`imagemagick_render::dimensions`, from in-memory
/// `DEVELOPED_SIZE` or the persisted PNG page header) -> `Some(size)`; `refused(path)` -> `None`;
/// raw sample dump (`is_raw_sample`) -> `raw_geometry(path)` (shape from file length; `None` when
/// no shape fits); else `(WAITING_BOX, WAITING_BOX)` while the picture is due.
///
/// The size is the developed picture's own (`src/ui/preview_window/load.rs::load_magick_picture`
/// scales it by the picture scale; layout scales by the same). The wait box is deliberately not
/// the room the engine is asked for: the room is the ceiling the picture is developed at, chosen
/// before the picture's size exists (`src/ui/preview_window/load_dispatch.rs::PendingLoad::room`).
///
/// Also the Images fallback (`picture_box(path).or_else(|| magick_box(path))`) where in-app/WIC
/// readers measure nothing (camera raw without codec, `.heic` without HEIF extension).
pub(super) fn magick_box(path: &Path) -> Option<(u32, u32)> {
    if !imagemagick_render::available() {
        // No engine installed: `[magick]`-only names have no in-app reader to fall back to.
        return None;
    }

    if let Some(size) = imagemagick_render::dimensions(path) {
        return Some(size);
    }

    // A file the engine has already turned down is not one to wait for.
    if imagemagick_render::refused(path) {
        return None;
    }

    // Raw sample dump: headerless, so ImageMagick cannot measure it either; `raw_geometry`
    // derives the shape from file length. A length that settles no shape -> `None` (preview
    // dropped rather than waiting for a conversion the engine would refuse).
    if imagemagick_render::is_raw_sample(path) {
        return imagemagick_render::raw_geometry(path);
    }

    Some((office_preview::WAITING_BOX, office_preview::WAITING_BOX))
}

/// A picture's own drawn size, read the way the loader reads it: image-crate header first (or
/// codec/embedded-preview dimension for camera raws,
/// `src/ui/preview_window/pixels.rs::image_dimensions_with_header_check`), then the ImageMagick
/// box/wait for a raw whose WIC frame is a thumbnail.
///
/// CONTRACT: EXIF/XMP orientation (`crate::formats::metadata::read(path).orientation(&settings)`
/// with `Settings::current()`) is applied via `crate::formats::metadata::oriented_size`, matching
/// `src/ui/preview_window/load.rs::load_static_image` — without it a landscape picture gets a
/// portrait box. GOTCHA: `codec_frame_is_a_thumbnail` + Magick gate + engine available + not
/// refused -> `magick_box(path)` (the converter draws that frame:
/// `src/ui/preview_window/load_dispatch.rs::load_picture`).
pub(super) fn picture_dimensions(path: &Path) -> Option<(u32, u32)> {
    if crate::formats::magick_formats::codec_frame_is_a_thumbnail(path)
        && PreviewType::Magick.enabled()
        && imagemagick_render::available()
        && !imagemagick_render::refused(path)
    {
        return magick_box(path);
    }

    let settings = crate::formats::metadata::Settings::current();
    let orientation = crate::formats::metadata::read(path).orientation(&settings);

    image_dimensions_with_header_check(path)
        .map(|(width, height)| crate::formats::metadata::oriented_size(width, height, orientation))
}

/// Box a picture is placed at, measured off the preview thread (`MeasureScope::File`, wait
/// `(WAITING_BOX, WAITING_BOX)`): a header read can block on a stalled volume, so the hover shows
/// the spinner instead of standing with neither spinner nor preview (`measured_off_the_tick`).
pub(super) fn picture_box(path: &Path) -> Option<(u32, u32)> {
    let source = path.to_path_buf();

    measured_off_the_tick(
        path,
        MeasureScope::File,
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        move || picture_dimensions(&source),
    )
}

/// Whether this hover is a wait for an engine-produced result rather than a drawable preview: an
/// Office document with no page yet (`SourceKind::None`), or any file whose engine render is due —
/// a render-engine page (`libre_render_is_due_with_probe`: `[libre]` list or an Office document
/// the engine draws), a Magick picture, a PeaZip listing or a Calibre book
/// (`src/ui/preview_window/engine_render.rs::{libre,magick,peazip,calibre}_render_is_due_with_probe`).
///
/// Layout places such a hover as the spinner's own box at the pointer's own corner
/// (`at_the_pointer_corner` in `src/ui/preview_window/event_loop.rs`); the engine-ready replay
/// lays it out again at the real box. Also asked by the cold-pin take-up
/// (`src/ui/preview_window/pin_install.rs::a_cold_pins_file_is_owed_of`).
///
/// Path-only form: reads `HoverFacts::read(path)` and delegates to
/// `page_is_on_the_way_with(&hover.probe)` (one `Probe::read` in total; for callers with no hover
/// yet: owed-promotion fallback in `event_loop.rs`, tests). Callers holding a `HoverFacts`
/// (`event_loop.rs` Show/pin-await arms, `pin_install.rs`, `pin_swap.rs`) pass `&hover.probe`
/// directly and spend no `Probe::read` beyond `HoverFacts::read`'s one.
pub(super) fn page_is_on_the_way(path: &Path) -> bool {
    page_is_on_the_way_with(&HoverFacts::read(path).probe)
}

/// Probe-reusing form of `page_is_on_the_way`: `probe` is the caller's already-read
/// `HoverFacts::probe`, and every engine tier classifies from it through `content_type::answer`
/// (`*_render_is_due_with_probe`) — **zero** extra `Probe::read` calls
/// (`src/ui/preview_window/tests/hover.rs::a_hover_reads_the_files_entry_once`).
///
/// ORDER: Office wait (Document name + bytes not another kind + `source_kind == None`) OR
/// `libre_render_is_due_with_probe` OR `magick_render_is_due_with_probe` OR
/// `peazip_render_is_due_with_probe` OR `calibre_render_is_due_with_probe` (short-circuit, first
/// `true` answers). The bytes-outrank-name guard is `content_names_another_kind_of(probe,
/// Document)` (same rule as `engine_render::office_render_is_due`), answered from the probe
/// instead of a second `HoverFacts::read` (`content_names_another_kind`).
pub(super) fn page_is_on_the_way_with(probe: &crate::formats::content_type::Probe) -> bool {
    let path = probe.path();

    // A file whose bytes name another kind is not an Office page: the render tier asks the same
    // bytes-outrank-name rule before requesting one (`engine_render::office_render_is_due`).
    // Placing it at the pointer as a page wait would wait for nothing.
    let office = previewed_as(path, PreviewType::Document)
        && !content_names_another_kind_of(probe, PreviewType::Document)
        && matches!(
            office_preview::source_kind(path),
            office_preview::SourceKind::None
        );

    office
        || libre_render_is_due_with_probe(probe)
        || magick_render_is_due_with_probe(probe)
        || peazip_render_is_due_with_probe(probe)
        || calibre_render_is_due_with_probe(probe)
}

/// Size the layout should place and scale a preview from, for a caller with no `HoverFacts` yet:
/// reads `HoverFacts::read(path)` and delegates to `media_dimensions_of`.
///
/// The text box it returns is an intrinsic size like a PDF page's: measured within the display
/// room, fitted beside the cursor by layout, then re-measured at the fitted width
/// (`text_preview_layout`).
pub(super) fn media_dimensions(
    path: &Path,
    bounds: ScreenBounds,
    dpi: u32,
    screen_height: u32,
) -> Option<(u32, u32)> {
    media_dimensions_of(&HoverFacts::read(path), path, bounds, dpi, screen_height)
}

/// Same as `media_dimensions`, reusing a `HoverFacts` the caller already read (the form the
/// `Show`/`ShowKeyboard` arms, pin geometry and pin take-up ask it in, so a hover reads one
/// directory entry rather than one per question; see `HoverFacts`).
pub(super) fn media_dimensions_of(
    hover: &HoverFacts,
    path: &Path,
    bounds: ScreenBounds,
    dpi: u32,
    screen_height: u32,
) -> Option<(u32, u32)> {
    // Bytes first, matching the loader and the scale choice: a `.txt` whose bytes are a picture is
    // measured as that picture. `Content::Foreign` (bytes name no previewable format) comes down
    // the name chain below and ends at `get_media_dimensions_of`'s `None`.
    if let crate::formats::content_type::Content::Kind(kind) = hover.route.content {
        return match kind {
            // Room-dependent kinds: bounds/dpi/screen_height are only available here, so these do
            // not go through `media_dimensions_of_kind`; engine-drawn HTML takes the page box.
            PreviewType::Text if html_is_engine_drawn(path) && PreviewType::Text.enabled() => {
                Some(html_page_box())
            }
            // App-painted text: measured in the `text_scale` room at the screen-height font size.
            PreviewType::Text => text_box(path, bounds, dpi, screen_height),
            PreviewType::Archives => archive_box_off_the_tick(path, bounds, dpi, screen_height),
            PreviewType::Peazip => peazip_box(path, bounds, screen_height),
            // Sound card: measured in the Audio Scaling room at that share's font size; the probe
            // is part of the same off-thread measure (see `audio_box`). Archives and Peazip above
            // are the other two room-dependent arms.
            PreviewType::Audio => audio_box(path, bounds, dpi, screen_height),
            _ => media_dimensions_of_kind(kind, path),
        };
    }

    // Engine-drawn HTML page for a name-routed (`Content::Unknown`) hover: nominal app box
    // (1280x800 scaled by `document_scale`), engine wraps inside it
    // (`src/ui/preview_window/video_hw.rs::html_page_box`).
    if html_is_engine_drawn(path) && PreviewType::Text.enabled() {
        return Some(html_page_box());
    }

    if hover.is_text() {
        return text_box(path, bounds, dpi, screen_height);
    }

    if previewed_as(path, PreviewType::Archives) {
        return archive_box_off_the_tick(path, bounds, dpi, screen_height);
    }

    // Engine-listed archive: `is_peazip_file` = `[peazip]` claim, not excluded, no `[archives]`
    // claim on the same name; `Peazip` gate on. Box = remembered engine listing's measured page
    // via `archive_box`, else wait box while due, else `None` (`peazip_box`).
    if peazip_formats::is_peazip_file(path) && PreviewType::Peazip.enabled() {
        return peazip_box(path, bounds, screen_height);
    }

    // Sound: the last room-dependent arm (card + probe; see `audio_box`).
    if hover.is_audio() {
        return audio_box(path, bounds, dpi, screen_height);
    }

    get_media_dimensions_of(hover, path)
}

/// Room a text page is measured in: display work area reduced by `text_scale`'s share
/// (`PreviewScale::target_scale`; fit variants and any share > 100% -> 1.0, i.e. the whole work
/// area; failed `CONFIG` lock -> 1.0).
///
/// Ceiling, not zoom: the setting names only the room text is wrapped/measured in; a page that
/// takes less keeps its own box (`text_box`), and a large `Font Size` (`text_font_scale_percent`)
/// cannot grow it past the share. UNIT: physical px of `bounds`; each axis rounded to nearest,
/// floored at 1.
pub(super) fn text_box_room(bounds: ScreenBounds) -> (u32, u32) {
    let share = CONFIG
        .lock()
        .map(|config| config.text_scale.target_scale().unwrap_or(1.0).min(1.0))
        .unwrap_or(1.0);

    // Round to nearest rather than down: the share is a room to measure in, and a pixel cut from
    // it can drop a whole column or row. Floor at 1 for tiny rooms.
    let width = ((bounds.right - bounds.left).max(1) as f32 * share).round();
    let height = (bounds.height().max(1) as f32 * share).round();

    (width.max(1.0) as u32, height.max(1.0) as u32)
}

/// Font percent a sound card is built at for an `audio_scale` share:
/// `DEFAULT_TEXT_FONT_SCALE_PERCENT` (125%) scaled by `min(share, 1.0) /
/// (DEFAULT_AUDIO_SCALE_PERCENT / 100)` (anchor = 10%), rounded to whole percent.
///
/// CONTRACT: UNIT percent. Menu shares 25/20/15/10/7/5 (`src/shell/tray/ids.rs::AUDIO_SCALE_CHOICES`)
/// -> 313/250/188/125/88/63. Fit variants (`target_scale() == None`) -> share 1.0 -> 1250, clamped
/// to 1000 by `TextMetrics::new` (`sanitize_text_font_scale_percent`).
pub(super) fn audio_font_scale_percent(scale: PreviewScale) -> u32 {
    let share = scale.target_scale().unwrap_or(1.0).min(1.0);
    let anchor = DEFAULT_AUDIO_SCALE_PERCENT as f32 / 100.0;

    (DEFAULT_TEXT_FONT_SCALE_PERCENT as f32 * share / anchor).round() as u32
}

/// Audio Scaling room for a work area: card base room and the font percent it is built at
/// (`audio_font_scale_percent`). UNIT: `width`/`height` physical px, `font_scale_percent` percent.
pub(super) struct AudioRoom {
    pub(super) width: u32,
    pub(super) height: u32,
    #[cfg_attr(not(test), allow(dead_code))]
    pub(super) font_scale_percent: u32,
}

/// Room a sound's card is laid out over and the font percent it is built at. ORDER: share =
/// `min(target_scale or 1.0, 1.0)` (a share past the whole display is the whole display);
/// `font_scale_percent = audio_font_scale_percent(scale)`; padding =
/// `TextMetrics::new(dc, dpi, font_scale_percent).padding` (throwaway compatible DC);
/// `width = round(share * work_width) + 2*padding`, `height = round(share * work_height)`, both
/// floored at 1.
///
/// WHY padding on width: it is the card's own margin at that font and scales with the card like
/// window chrome under Windows scaling; card height is content-driven at that font, so the height
/// share is only a guard for a too-short room (`src/text/audio_preview/card.rs::measure`: width
/// clamped up to `MIN_CONTENT_ADVANCES` body advances + padding, `max_height` guard only).
pub(super) fn audio_box_room(bounds: ScreenBounds, scale: PreviewScale, dpi: u32) -> AudioRoom {
    let share = scale.target_scale().unwrap_or(1.0).min(1.0);
    let font_scale_percent = audio_font_scale_percent(scale);

    // Card margin at this share's font size; throwaway compatible DC just to read
    // `TextMetrics::padding` (`window_button_band` does the same).
    let dc = unsafe { CreateCompatibleDC(None) };
    let padding = TextMetrics::new(dc, dpi, font_scale_percent)
        .map(|metrics| metrics.padding)
        .unwrap_or(0);
    unsafe {
        let _ = DeleteDC(dc);
    }

    // Same round-to-nearest rule as `text_box_room`; floor at 1.
    let width = ((bounds.right - bounds.left).max(1) as f32 * share).round() + (padding * 2) as f32;
    let height = (bounds.height().max(1) as f32 * share).round();

    AudioRoom {
        width: width.max(1.0) as u32,
        height: height.max(1.0) as u32,
        font_scale_percent,
    }
}

/// Box a text page asks for, measured off the preview thread in `MeasureScope::Room` (wait
/// `(WAITING_BOX, WAITING_BOX)`): `src/text/text_preview/frame.rs::measure` at the
/// `text_box_room` cap, using `screen_height` + `current_text_options()` (font size follows screen
/// height, not DPI).
///
/// The room is part of the held-box key (`MeasureScope::Room`): a page wrapped to a narrower room
/// takes more rows, so a box held for another room would be a page laid out to the wrong one.
pub(super) fn text_box(
    path: &Path,
    bounds: ScreenBounds,
    dpi: u32,
    screen_height: u32,
) -> Option<(u32, u32)> {
    let (cap_width, cap_height) = text_box_room(bounds);
    let options = current_text_options();
    let source = path.to_path_buf();

    measured_off_the_tick(
        path,
        MeasureScope::Room {
            cap_width,
            cap_height,
            dpi,
            screen_height,
            theme: options.theme,
            font_scale_percent: options.font_scale_percent,
        },
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        move || text_preview::measure(&source, cap_width, cap_height, screen_height, options),
    )
}

/// On-thread `src/text/archive_preview.rs::measure` of an archive listing
/// (`archive_box_off_the_tick` is the in-app/off-thread counterpart). Called by `peazip_box`
/// once the engine's listing is in `archive_listing::LISTINGS` (cache hit, no archive walk).
pub(super) fn archive_box(
    path: &Path,
    bounds: ScreenBounds,
    screen_height: u32,
) -> Option<(u32, u32)> {
    let cap_width = (bounds.right - bounds.left).max(1) as u32;
    let cap_height = bounds.height().max(1) as u32;

    archive_preview::measure(
        path,
        cap_width,
        cap_height,
        screen_height,
        current_archive_options(),
    )
}

/// Box a PeaZip-engine archive is placed at. ORDER: `peazip_render::available_for(path)` false ->
/// `None`; `archive_box` (remembered engine listing measured at the archive page's own size;
/// `None` until the listing exists) -> `Some(size)`; `refused(path)` -> `None`; else
/// `(WAITING_BOX, WAITING_BOX)` while the kind's listing is due.
///
/// The wait box is not the page's shape (the engine's answer is not in yet): it is placed as the
/// spinner at the pointer's own corner and laid out again by the PeaZip-ready replay. Same
/// listing either way — in-app or engine-produced — because `archive_listing::listing_for` stores
/// both in `LISTINGS` and `archive_preview` does not know which wrote it.
pub(super) fn peazip_box(
    path: &Path,
    bounds: ScreenBounds,
    screen_height: u32,
) -> Option<(u32, u32)> {
    if !peazip_render::available_for(path) {
        // No engine, or an installation missing the tool this name routes to (`available_for`):
        // `None` -> no preview rather than a page of something else.
        return None;
    }

    if let Some(size) = archive_box(path, bounds, screen_height) {
        return Some(size);
    }

    // A file the engine has already turned down is not one to wait for.
    if peazip_render::refused(path) {
        return None;
    }

    Some((office_preview::WAITING_BOX, office_preview::WAITING_BOX))
}

/// Re-place a text hover's box for the width the layout actually gave it; returns the (possibly)
/// re-placed layout and the re-measured size for the wait to re-place from.
///
/// WHY: `text_box` measures at the display room (work-area width), and layout may shrink that box
/// whole (`compute_mouse_layout`); text wraps at the final width, so a narrower box needs MORE rows
/// than the proportional height leaves and the frame would clip lines below. Re-measure with
/// `text_preview::measure` at `(layout.preview_w.min(room.0), layout.max_height.min(room.1))`, then
/// `place(size)` (the caller's closure re-places with `HoverPlacement { orig_dims: size, .. }`).
///
/// CONTRACT: returns `(layout, Some(size))` when re-placed; `(layout, None)` for non-text, a
/// browser-drawn HTML page (`hover.html_drawn_by_the_engine`: the engine wraps inside the box
/// `media_dimensions` gave it, `html_page_box`), a measure still running (`measure_waiting`),
/// measure failure, or a `place` that yields `None`. The returned size is stored back into
/// `placement.orig_dims` in the `Show` arm so the wait re-places from the wrapped height
/// (`src/ui/preview_window/load_dispatch.rs::HoverPlacement`).
///
/// The `room` min-clamp keeps the re-measure inside `text_scale`'s ceiling; at `Fit to Screen` the
/// room is the whole work area and nothing clamps.
pub(super) fn text_preview_layout(
    hover: &HoverFacts,
    path: &Path,
    layout: PreviewLayout,
    bounds: ScreenBounds,
    screen_height: u32,
    place: impl FnOnce((u32, u32)) -> Option<PreviewLayout>,
) -> (PreviewLayout, Option<(u32, u32)>) {
    if !hover.is_text() {
        return (layout, None);
    }

    // Engine-drawn HTML page: keeps the box `media_dimensions` measured; the engine wraps inside
    // it, so re-measuring here would produce a second, wrong box (`html_page_box`).
    if hover.html_drawn_by_the_engine() {
        return (layout, None);
    }

    // A measure for this file is still running (`measured_off_the_tick` spawned it): nothing to
    // wrap yet, and asking again would be a second read on the preview thread, which is what the
    // off-thread measure exists to avoid. The hover is laid out as the wait and replayed.
    if measure_waiting(path) {
        return (layout, None);
    }

    let room = text_box_room(bounds);
    let Some(size) = text_preview::measure(
        path,
        layout.preview_w.min(room.0),
        layout.max_height.min(room.1),
        screen_height,
        current_text_options(),
    ) else {
        return (layout, None);
    };

    match place(size) {
        Some(placed) => (placed, Some(size)),
        None => (layout, None),
    }
}

/// Effective DPI of the display nearest `(x, y)`: the scale every logical-px layout margin is
/// multiplied by (`pointer.rs::logical_px`, `dpi / 96`). Text preview font size uses that
/// display's full screen height instead (`displays.rs::screen_height_at`).
///
/// `displays::dpi_at` -> `display_at(&DESKTOPS, x, y)`: asks the display under the point (not the
/// window there, which carries its own process's scale) through the adapter's one-entry
/// last-monitor DPI cache (`Desktop::scale_of`); no named display falls back to the primary work
/// area at `BASELINE_DPI` (96) in `displays::display_at`.
pub(crate) fn monitor_dpi_from_point(x: i32, y: i32) -> u32 {
    dpi_at(x, y)
}
