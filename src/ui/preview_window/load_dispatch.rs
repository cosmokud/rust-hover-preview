//! Load request/answer types (`LoadRequest`, `LoadResult`), the kind-to-loader dispatch
//! (`load_media`), and pending-load placement state (`HoverPlacement`, `PendingLoad`).

use super::*;

/// Route `path` to its kind's loader and return the frame, or the engine-kind handover.
///
/// CONTRACT: `max_width` x `max_height` is the box every loader draws inside. The preview window
/// is sized to the returned frame, not to the layout's planned box (`render_layered_preview_at`),
/// so a frame larger than the box would hang off the display edge; a source that ignores the box
/// (`Windows.Data.Pdf` destinations are DIPs, scaled by the display) is fitted back by
/// `pdf_preview::fit_drawn_page`.
///
/// `text_font_scale_percent`: `Some(percent)` overrides the configuration's `Font Size` (tray
/// `Text -> Font Size`) for a pin's page (the reader's zoom, passed by `pin_media_load` from
/// `reader_text_size`; see `step_pinned_text_size`); `None` uses the configuration's
/// `text_font_scale_percent`.
/// UNIT: percent font scale (`1..=1000`, `sanitize_text_font_scale_percent`).
///
/// Engine-drawn sources (SVG document, font specimen, engine-drawn HTML) have no frame of this
/// app's: they return a kind-only `MediaData` with empty `frames` (`engine_svg_media` /
/// `engine_font_media`, `MediaType::EngineSvg` / `EngineFont`), and the install path hands the
/// hover to the engine's window.
///
/// `resume_at`: the frame index a decode begins at, for playing pictures only. A pin box change
/// or take-up carries its playhead so resizing does not restart the animation (`keep_animation_place`);
/// hover, walk and non-playing kinds pass `0`.
/// UNIT: 0-based frame index in the file (`ImageFrame::file_index`); `0` = first frame.
#[allow(clippy::too_many_arguments)] // Each argument is a distinct load fact (box, scale, display, text size, resume, cache).
pub(super) fn load_media(
    path: &PathBuf,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    dpi: u32,
    screen_height: u32,
    text_font_scale_percent: Option<u32>,
    cancel: Arc<AtomicBool>,
    resume_at: usize,
    remember: bool,
) -> Option<MediaData> {
    if cancel.load(Ordering::Acquire) {
        return None;
    }

    // Cloud-only file: refused before any loader reads bytes. The hook refuses these too, but
    // this is the boundary that reads, so it re-checks from the same `HoverFacts` entry read
    // that supplies the probe and route (`HoverFacts::read`).
    let hover = HoverFacts::read(path);

    if hover.probe.needs_download() {
        return None;
    }

    // Content outranks name where they disagree: `Kind` wins (a `.docx` holding MP4 bytes routes
    // as video), `Foreign` previews as nothing, `Unknown` defers to the name router
    // (`HoverFacts::routed_kind`; see `crate::formats::content_type::Content`).
    match hover.route.content {
        crate::formats::content_type::Content::Kind(_) => {}
        crate::formats::content_type::Content::Foreign => return None,
        crate::formats::content_type::Content::Unknown => {}
    }

    // The router's answer, computed once in `HoverFacts::read` from the entry already in hand and
    // in the same order the hook admission gate asked (`src/formats/routing.rs::resolve`).
    if hover.routed_kind().is_none() {
        // No kind claims the name or content: the picture path is the fallback. An SVG-named file
        // still goes to the drawing engine when `webview_preview::draws` allows, even if a
        // hand-edited list dropped it: the drawing half is the extension's (`svg`/`svgz`; see
        // `HoverFacts::svg_document`), not list-claimed. The hook refuses such a file before a
        // hover reaches here (`src/shell/explorer_hook/probe_trace.rs::is_media_file`); this is the
        // other road — content named no kind either.
        if hover.svg_document() {
            return webview_preview::draws(path).then(engine_svg_media);
        }

        return load_picture(
            path,
            max_width,
            max_height,
            preview_scale,
            &cancel,
            resume_at,
            remember,
        );
    }

    load_media_of_kind(
        &hover,
        path,
        max_width,
        max_height,
        preview_scale,
        dpi,
        screen_height,
        text_font_scale_percent,
        cancel,
        resume_at,
        remember,
    )
}

/// Dispatch a routed kind to its loader; called by `load_media` whenever
/// `HoverFacts::routed_kind` is `Some` (content `Kind` wins over content `Unknown` + name-claimed
/// route; see `HoverFacts::routed_kind`).
///
/// CONTRACT: kind-enabled gates are not re-asked here — the hook admission gate
/// (`src/shell/explorer_hook/probe_trace.rs::is_media_file_with_facts`) already applied
/// `enabled_in`. The Text arm still asks the secret-file gate (`text_dont_preview_secrets`), and
/// `load_picture` asks `PreviewType::Magick::enabled()` for codec-thumbnail raws.
#[allow(clippy::too_many_arguments)] // Each argument is a distinct load fact (box, scale, display, text size, resume, cache).
pub(super) fn load_media_of_kind(
    hover: &HoverFacts,
    path: &PathBuf,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    dpi: u32,
    screen_height: u32,
    text_font_scale_percent: Option<u32>,
    cancel: Arc<AtomicBool>,
    resume_at: usize,
    remember: bool,
) -> Option<MediaData> {
    match hover.routed_kind() {
        Some(PreviewType::Videos) => {
            load_video_thumbnail(path, max_width, max_height, preview_scale)
        }
        // Full-mode pinned document: Chromium's viewer stands in the band
        // (`src/engines/pdf_viewer.rs`), so a raster here would be a page the browser immediately
        // covers (a walk to the next document would read the file twice). Answer the kind-only
        // media instead (`a_documents_media`).
        //
        // Asked only for the pin: `pinned() && the_pinned_document_is_full() &&
        // viewer_pdf_for(path).is_some()` == `pdf_viewer::chromium_draws(path, full)`. A hover is
        // always a raster card (one page is all a hover can show).
        Some(PreviewType::Ebook)
            if pinned()
                && the_pinned_document_is_full()
                && crate::engines::pdf_viewer::viewer_pdf_for(path).is_some() =>
        {
            Some(a_documents_media())
        }
        // Book readers: `HoverFacts::book_job` picks Comic (first plate out of the container) vs
        // Pdf (PDF engine page 1), from the router's page table (`book_job`), so a comic reached
        // by content is not read as a page of a nonexistent PDF. `native_job` `None` (unclaimed
        // route, non-native kind, poisoned `CONFIG`) falls back to `NativeJob::Pdf`
        // (`HoverFacts::book_job`; `src/formats/native_formats.rs::page_job`).
        Some(PreviewType::Ebook) => match hover.book_job() {
            native_formats::NativeJob::Comic => {
                load_comic_page(path, max_width, max_height, preview_scale)
            }
            _ => load_pdf_first_page(path, max_width, max_height, preview_scale),
        },
        Some(PreviewType::Archives) => load_archive_preview(
            path,
            max_width,
            max_height,
            dpi,
            screen_height,
            current_archive_options(),
            MediaType::Archive,
            &cancel,
        ),
        // Full-mode pinned document/book converted whole: Chromium-drawn for the same reason as
        // the Ebook arm above. `viewer_pdf_for(path).is_some()` is `pdf_viewer::chromium_draws`'s
        // file half; MicrosoftOffice resolves only its whole `-full` export, never the one-page
        // hover export (`src/engines/pdf_viewer.rs::viewer_pdf_for`). A document still converting,
        // or one the app's own tier draws, falls through to its arm below.
        Some(PreviewType::Document | PreviewType::Libre | PreviewType::Calibre)
            if pinned()
                && the_pinned_document_is_full()
                && crate::engines::pdf_viewer::viewer_pdf_for(path).is_some() =>
        {
            Some(a_documents_media())
        }
        Some(PreviewType::Document) => {
            load_office_preview(path, max_width, max_height, preview_scale, &cancel)
                .or_else(|| load_engine_page_for_office(path, max_width, max_height, preview_scale))
        }
        Some(PreviewType::Libre) => libreoffice_render::rendered_page(path).and_then(|page| {
            load_engine_page(
                &page,
                MediaType::Libre,
                max_width,
                max_height,
                preview_scale,
            )
        }),
        Some(PreviewType::Magick) => load_magick_picture(
            path,
            max_width,
            max_height,
            preview_scale,
            &cancel,
            remember,
        ),
        // Engine-listed archive: the listing is already in the archive cache under the file's key
        // (`peazip_render_is_due` checks the same cache), so `load_archive_preview` measures and
        // paints it without knowing which engine wrote it; an unanswered file has no cached
        // listing, returns `None`, and `awaiting_render` keeps the wait armed.
        Some(PreviewType::Peazip) => load_archive_preview(
            path,
            max_width,
            max_height,
            dpi,
            screen_height,
            current_archive_options(),
            MediaType::Peazip,
            &cancel,
        ),
        Some(PreviewType::Calibre) => calibre_render::rendered_page(path)
            .and_then(|page| load_book_page(&page, max_width, max_height, preview_scale)),
        Some(PreviewType::Design) => {
            load_design_preview(path, max_width, max_height, preview_scale, remember)
        }
        // Drawing split (extension-based, `HoverFacts::svg_document`): an SVG document goes to the
        // engine as kind-only `engine_svg_media` when `webview_preview::draws` allows; a replayed
        // metafile/EPS stays with `load_vector_preview`. Content already answered that the file is
        // a drawing at all.
        Some(PreviewType::Vector) => {
            if hover.svg_document() {
                webview_preview::draws(path).then(engine_svg_media)
            } else {
                load_vector_preview(path, max_width, max_height, preview_scale, remember)
            }
        }
        // Engine-drawn HTML: kind-only `engine_svg_media`; the engine's window is the preview
        // (`HoverFacts::html_drawn_by_the_engine`; see `engine_svg_media`).
        Some(PreviewType::Text) => {
            // Secret files refused while `text_dont_preview_secrets` is on; default true, and a
            // poisoned `CONFIG` lock also refuses.
            if CONFIG
                .lock()
                .map(|c| c.text_dont_preview_secrets)
                .unwrap_or(true)
                && crate::formats::secret_files::is_secret_file(path)
            {
                return None;
            }
            if hover.html_drawn_by_the_engine() {
                Some(engine_svg_media())
            } else {
                // A pinned page keeps its reader-set size; `None` (hover) uses the configuration's
                // `Font Size` (`text_font_scale_percent`, tray `Text -> Font Size`;
                // `current_text_options`; see `load_media`).
                let mut options = current_text_options();
                if let Some(percent) = text_font_scale_percent {
                    options.font_scale_percent = percent;
                }

                load_text_preview(path, max_width, max_height, dpi, screen_height, options)
            }
        }
        // Hover card painted from probed track facts (`audio_track::probed`, memo filled by
        // `audio_box`'s measure); the player is started by the loop, not here.
        Some(PreviewType::Audio) => load_audio_card(path, max_width, max_height, dpi),
        // Font specimen only when the file probes as a font and WebView2 can draw it; answers
        // kind-only `engine_font_media` (`MediaType::EngineFont`; see `font_preview::probe`).
        Some(PreviewType::Fonts) => (font_preview::probe(path).is_some()
            && webview_preview::draws(path))
        .then(engine_font_media),
        Some(PreviewType::Images) => load_picture(
            path,
            max_width,
            max_height,
            preview_scale,
            &cancel,
            resume_at,
            remember,
        )
        // Installed ImageMagick converter as fallback where the in-app readers came back empty: a
        // camera raw with no codec, a `.heic` with no HEIF extension. Either the developed picture
        // is already in hand (`load_magick_picture`) or the wait is the engine's
        // (`magick_fallback_is_due`; see `src/formats/routing.rs::chain`, `magick_box`).
        .or_else(|| {
            load_magick_picture(
                path,
                max_width,
                max_height,
                preview_scale,
                &cancel,
                remember,
            )
        })
        // Last fallback: the camera's embedded preview in a raw, only once the engine is absent or
        // has refused / is not owed the file (a JPEG or PNG never reaches here; readers answered).
        .or_else(|| {
            // Wait for the engine only when the loop will actually request it
            // (`magick_render_is_due`): a file the layout already measured a picture for (an
            // embedded preview) would otherwise wait for an engine run that never happens.
            let engine_still_owed = crate::engines::imagemagick_render::available()
                && !crate::engines::imagemagick_render::refused(path)
                && magick_render_is_due(path);
            if engine_still_owed {
                None
            } else {
                load_raw_preview(path, max_width, max_height, preview_scale, remember)
            }
        }),

        // f3d renders the model into its own window (`src/ui/preview_window/f3d_player.rs`); the
        // frame loaded here is only the wait's placeholder box (`load_model_preview`).
        Some(PreviewType::Models) => load_model_preview(path, max_width, max_height),

        // Defensive: `load_media` routes `routed_kind().is_none()` to `load_picture` before here.
        None => None,
    }
}

/// Placeholder frame for a model: the whole box filled with uniform dark gray, nothing of the scene.
///
/// f3d renders the scene into a window of its own adopted by a host
/// (`src/ui/preview_window/f3d_player.rs`), so what is behind that window while it starts is this
/// app's own rectangle at the window's size.
pub(super) fn load_model_preview(
    path: &Path,
    max_width: u32,
    max_height: u32,
) -> Option<MediaData> {
    // No f3d installed, or f3d refused the file: same answer as a video on a machine with no
    // player — no preview.
    if !f3d_render::available() || f3d_render::refused(path) {
        return None;
    }

    let width = max_width.max(1);
    let height = max_height.max(1);
    // UNIT: BGRA pixels, all channels 40 (uniform dark gray); same fill as a waiting video's
    // placeholder frame (`load_video_thumbnail`).
    let pixels = vec![40u8; width as usize * height as usize * 4];

    Some(MediaData {
        frames: vec![Arc::new(ImageFrame::new(pixels, width, height, 0))],
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::Model,
        stream_cancel: None,
        video_process: None,
        loading_start: None,
        text_state: None,
        audio_scale: None,
        animation: AnimationPlayback::default(),
        paused: false,
        shown_for_the_hand: None,
    })
}

/// Picture path: the file-bytes-chosen animated reader for playing pictures, else the still decoder.
///
/// Reached where `load_media` has no routed kind (picture fallback) and from the `Images` arm
/// (content- or name-claimed pictures). `native_formats::picture_job` decides the reader from the
/// file's own bytes first (a one-frame `.gif` is a still; the animated reader is never asked), and
/// it reads no `CONFIG` and takes no lock across the head read.
pub(super) fn load_picture(
    path: &PathBuf,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    cancel: &Arc<AtomicBool>,
    resume_at: usize,
    remember: bool,
) -> Option<MediaData> {
    // A raw whose WIC codec decoded an embedded thumbnail rather than the frame belongs to the
    // ImageMagick converter: `load_magick_picture` answers the developed picture or `None` (the
    // wait the loop asks the engine for, `magick_render_is_due`; see `codec_frame_is_a_thumbnail`).
    // Converter off, unavailable, or refused -> fall through to the codec frame.
    if crate::formats::magick_formats::codec_frame_is_a_thumbnail(path)
        && PreviewType::Magick.enabled()
        && crate::engines::imagemagick_render::available()
        && !crate::engines::imagemagick_render::refused(path)
    {
        return load_magick_picture(path, max_width, max_height, preview_scale, cancel, remember);
    }

    let job = native_formats::picture_job(path);

    match job {
        native_formats::NativeJob::AnimatedGif => {
            if let Some(media) = load_animated_gif(
                path,
                max_width,
                max_height,
                preview_scale,
                Arc::clone(cancel),
                resume_at,
            ) {
                return Some(media);
            }
        }
        native_formats::NativeJob::AnimatedWebp => {
            if let Some(media) = load_animated_webp(
                path,
                max_width,
                max_height,
                preview_scale,
                Arc::clone(cancel),
                resume_at,
            ) {
                return Some(media);
            }
        }
        native_formats::NativeJob::AnimatedApng => {
            if let Some(media) = load_animated_apng(
                path,
                max_width,
                max_height,
                preview_scale,
                Arc::clone(cancel),
                resume_at,
            ) {
                return Some(media);
            }
        }
        native_formats::NativeJob::AnimatedJxl => {
            if let Some(media) = load_animated_jxl(
                path,
                max_width,
                max_height,
                preview_scale,
                Arc::clone(cancel),
                resume_at,
            ) {
                return Some(media);
            }
        }
        native_formats::NativeJob::AnimatedHeif => {
            if let Some(media) = load_animated_heif(
                path,
                max_width,
                max_height,
                preview_scale,
                Arc::clone(cancel),
                resume_at,
            ) {
                return Some(media);
            }
        }
        native_formats::NativeJob::Picture
        | native_formats::NativeJob::PictureCodec
        | native_formats::NativeJob::Text
        | native_formats::NativeJob::SvgDocument
        | native_formats::NativeJob::Metafile
        | native_formats::NativeJob::Eps
        | native_formats::NativeJob::FontSpecimen
        | native_formats::NativeJob::Pdf
        | native_formats::NativeJob::Comic
        | native_formats::NativeJob::Psd
        | native_formats::NativeJob::Project
        | native_formats::NativeJob::ArchiveZip
        | native_formats::NativeJob::ArchiveSevenZ
        | native_formats::NativeJob::ArchiveRar
        | native_formats::NativeJob::ArchiveTar
        | native_formats::NativeJob::ArchiveTarGz
        | native_formats::NativeJob::VideoMediaFoundation
        | native_formats::NativeJob::AudioMediaFoundation => {}
    }

    // `NativeJob::Picture`/`PictureCodec`, or an animated reader that returned `None`: decode the
    // still. A cancelled load already returned above; nothing is decoded twice.
    if cancel.load(Ordering::Acquire) {
        return None;
    }
    load_static_image(path, max_width, max_height, preview_scale, remember)
}

/// Answer from the background loader worker for one `LoadRequest`.
pub(super) struct LoadResult {
    pub(super) generation: u64,
    pub(super) path: PathBuf,
    pub(super) media: Option<MediaData>,
    /// Nothing to draw yet and an engine page/picture/listing is owed: the loop keeps the
    /// `PendingLoad` armed (marks `awaiting_engine`) instead of taking the empty answer as failure
    /// (see `load_media_of_kind`'s engines and the loop's `result.awaiting_render` arm).
    pub(super) awaiting_render: bool,
}

/// Decode request consumed by the dedicated loader worker (`spawn_load_worker`).
pub(super) struct LoadRequest {
    pub(super) generation: u64,
    pub(super) path: PathBuf,
    pub(super) max_width: u32,
    pub(super) max_height: u32,
    pub(super) preview_scale: PreviewScale,
    pub(super) dpi: u32,
    /// Full pixel height of the display the load is for; a text page's font size is a share of
    /// this (`load_text_preview` -> text metrics).
    pub(super) screen_height: u32,
    pub(super) cancel: Arc<AtomicBool>,
}

/// Single-slot mailbox `(pending request, condvar)` shared by the preview loop and the loader
/// worker.
/// CONTRACT: `queue_load_request` replaces any unsent request (latest wins) without setting the
/// displaced request's `cancel`; the loop cancels the previous load's `Arc` itself before queueing.
pub(super) type LoadRequestSlot = Arc<(Mutex<Option<LoadRequest>>, Condvar)>;

/// Publish `request` as the slot's newest pending load and wake the worker.
pub(super) fn queue_load_request(slot: &LoadRequestSlot, request: LoadRequest) {
    let (lock, cvar) = &**slot;
    if let Ok(mut pending) = lock.lock() {
        *pending = Some(request);
        cvar.notify_one();
    }
}

/// Drop the slot's pending request, if any. Does not set any `cancel` flag: callers hold the `Arc`
/// and cancel it themselves.
pub(super) fn clear_load_request(slot: &LoadRequestSlot) {
    let (lock, _) = &**slot;
    if let Ok(mut pending) = lock.lock() {
        *pending = None;
    }
}

/// Start the dedicated loader thread: owns its COM apartment and decodes the newest queued
/// `LoadRequest`, sending each answer on `result_tx`.
///
/// ORDER: `pdf_preview::initialize_apartment` and `wic_image::initialize_apartment` run before
/// the first load (`Windows.Data.Pdf` and WIC both need an MTA); loop runs while `RUNNING`.
pub(super) fn spawn_load_worker(
    request_slot: LoadRequestSlot,
    result_tx: Sender<LoadResult>,
) -> std::thread::JoinHandle<()> {
    std::thread::spawn(move || {
        // ORDER: MTA apartment before any load — Windows.Data.Pdf (PDF pages) and WIC (codec
        // decoded pictures) both need one.
        pdf_preview::initialize_apartment();
        wic_image::initialize_apartment();

        while RUNNING.load(Ordering::Acquire) {
            let mut request = {
                let (lock, cvar) = &*request_slot;
                let mut pending = match lock.lock() {
                    Ok(guard) => guard,
                    Err(_) => break,
                };

                while pending.is_none() && RUNNING.load(Ordering::Acquire) {
                    pending = match cvar.wait(pending) {
                        Ok(guard) => guard,
                        Err(_) => return,
                    };
                }

                if !RUNNING.load(Ordering::Acquire) {
                    break;
                }

                match pending.take() {
                    Some(req) => req,
                    None => continue,
                }
            };

            // Coalesce: newest queued request wins; the displaced request's cancel flag is set.
            {
                let (lock, _) = &*request_slot;
                if let Ok(mut pending) = lock.lock() {
                    if let Some(newer) = pending.take() {
                        request.cancel.store(true, Ordering::Release);
                        request = newer;
                    }
                } else {
                    break;
                }
            }

            if request.cancel.load(Ordering::Acquire) {
                continue;
            }

            // GOTCHA: a decoder panic answers `None` (no preview) so the loader thread survives.
            let media = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                load_media(
                    &request.path,
                    request.max_width,
                    request.max_height,
                    request.preview_scale,
                    request.dpi,
                    request.screen_height,
                    // Hover: no reader-sized page, use the configuration's `Font Size`
                    // (`text_font_scale_percent`; `load_media`).
                    None,
                    Arc::clone(&request.cancel),
                    // Hover: begin at the file's first frame.
                    0,
                    // Hover: store a built frame in the image cache (`remember`).
                    true,
                )
            }))
            .unwrap_or(None);

            // Every engine a hover can be waiting on must be asked here. Missing a kind is not
            // only a missing spinner: `None` with `awaiting_render == false` is the loop's
            // failure-mark branch (`take_the_wait_as_failed`), which never asks the engine and
            // drops the hover — e.g. the PeaZip listing or the Calibre-converted book page
            // (`peazip_render_is_due`, `calibre_render_is_due`).
            let awaiting_render = media.is_none()
                && (office_render_is_due(&request.path, request.max_width)
                    || libre_render_is_due(&request.path)
                    // Empty answer from the app's readers for a picture the converter owns: the
                    // engine is owed it (`magick_fallback_is_due`; the layout's held box adds
                    // nothing once the read itself has answered).
                    || magick_fallback_is_due(&request.path)
                    || peazip_render_is_due(&request.path)
                    || calibre_render_is_due(&request.path));

            let _ = result_tx.send(LoadResult {
                generation: request.generation,
                path: request.path.clone(),
                media,
                awaiting_render,
            });
        }
    })
}

/// Spinner delay for a new hover load: `spinner_delay_ms` from configuration, clamped
/// (`sanitize_spinner_delay_ms`, `0..=MAX_SPINNER_DELAY_MS`; `DEFAULT_SPINNER_DELAY_MS` = 250 on
/// poisoned lock).
///
/// Read per load start so a config edit reaches the next hover without restart. The window is
/// hidden while a load runs, so a load finishing inside the delay goes straight from nothing to
/// the preview; `0` puts the spinner up with the load (see `PendingLoad::spinner_due`).
pub(super) fn load_spinner_delay() -> Duration {
    let millis = CONFIG
        .lock()
        .map(|config| sanitize_spinner_delay_ms(config.spinner_delay_ms))
        .unwrap_or(DEFAULT_SPINNER_DELAY_MS);

    Duration::from_millis(millis)
}

/// What re-placing a hover's preview for a moving pointer needs, kept on the pending load.
///
/// WHY: the size is not re-measured per tick (a cursor moving along the item finds the same
/// media; re-measuring per tick would re-read a header, listing or document). Only the place is
/// recomputed — that is what the cursor decides. A text page's wrapped size is measured once
/// before the wait starts and stored back in `orig_dims` (`text_preview_layout`), so re-placement
/// steps around the name using the frame's real rows.
#[derive(Clone, Copy)]
pub(super) struct HoverPlacement {
    /// Measured media size in pixels the layout scales from; for a text page, the wrapped-frame
    /// size (`text_preview_layout`).
    pub(super) orig_dims: (u32, u32),
    /// Region the Explorer hook measured off the hovered item and whether it is the item's own
    /// text or a view column (`AvoidRegion`); placement keeps off it (`compute_mouse_layout`).
    pub(super) avoid: Option<AvoidRegion>,
    pub(super) follow_cursor: bool,
    pub(super) bypass_placement: bool,
    pub(super) preview_scale: PreviewScale,
    /// This placement is the waiting spinner's own box, not a preview's: placed at the pointer's
    /// corner by `compute_mouse_layout`'s pointer-corner rule (ignores `avoid` and
    /// `bypass_placement`) and held there while the wait runs (`waiting_placement`).
    pub(super) at_the_pointer_corner: bool,
}

/// Placement for a hover's waiting spinner: the `WAITING_BOX` arc at the pointer's own corner,
/// whatever preview it waits for (`at_the_pointer_corner`, scale 100%).
///
/// The arc is placed a pointer gap off the hand (`layout::POINTER_STANDOFF_PIXELS`, scaled by
/// dpi) so the hand stays off the window the pointer's messages land on and can still click or
/// probe the file the wait is for; it does not step around the item name (`compute_mouse_layout`).
pub(super) fn waiting_placement(placement: HoverPlacement) -> HoverPlacement {
    HoverPlacement {
        orig_dims: (office_preview::WAITING_BOX, office_preview::WAITING_BOX),
        preview_scale: PreviewScale::Percent(100),
        at_the_pointer_corner: true,
        ..placement
    }
}

/// Which boxes a `follow_pointer` call moved: the spinner's box (what is on screen while
/// loading) and the preview's (where the media lands and where an engine is told to draw).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct Followed {
    /// Spinner box changed (`spinner_pos`/`spinner_side`).
    pub(super) spinner: bool,
    /// Preview box changed (`pos_x`/`pos_y`/`width`/`height`).
    pub(super) preview: bool,
}

/// State of an in-flight load the hover is waiting on: spinner timing/placement, stale-reveal
/// guard, preview placement for pointer follow, and engine-wait markers.
pub(super) struct PendingLoad {
    pub(super) generation: u64,
    /// `HIDDEN_EPOCH` at load start. A hide after start moves the epoch; the load's answer is
    /// then abandoned (`a_load_is_abandoned`) unless it answers an owed cold press.
    pub(super) hide_epoch: u64,
    /// File this load is for: keys engine answers, hover replay and pointer-follow engine moves.
    pub(super) path: PathBuf,
    /// Clock origin for `spinner_due` and the `OFFICE_RENDER_WAIT_SECS` wait cap.
    pub(super) started: Instant,
    /// Preview box the layout gave this load, separate from the spinner box below.
    pub(super) pos_x: i32,
    pub(super) pos_y: i32,
    pub(super) width: u32,
    pub(super) height: u32,
    /// Display room (`ScreenBounds::room`) the hover's display has: render room for an engine page
    /// or picture conversion (`request_engine_render`; ImageMagick develops at `-resize WxH>`), so a
    /// slide exports at display width and a developed picture can be drawn at that size later.
    ///
    /// Deliberately not the load layout's own box: a wait is laid out as the spinner at the
    /// pointer corner (`waiting_placement`), whose room says nothing about the preview's final
    /// size — a ceiling that would leave a picture thumbnail-sized. Updated in `follow_pointer`
    /// when the pointer crosses displays.
    pub(super) room: (u32, u32),
    /// Whether the spinner frame is currently on screen (`spinner_due` gates showing it).
    pub(super) spinner_shown: bool,
    /// Spinner delay captured at load start (`load_spinner_delay`); same for every kind of wait (a
    /// decode, an Office page render, a browser start).
    pub(super) spinner_delay: Duration,
    /// Spinner box while waiting: the arc's `WAITING_BOX` at the pointer corner
    /// (`waiting_placement`), not the preview box (`pos_x`/`pos_y`/`width`/`height`).
    pub(super) spinner_pos: (i32, i32),
    pub(super) spinner_side: u32,
    /// Mouse hover placement to re-place with on pointer follow; `None` for a keyboard hover (its
    /// placement belongs to the item and does not follow).
    pub(super) placement: Option<HoverPlacement>,
    /// Chrome bar the hover wears, so pointer follow keeps the same bar reserve
    /// (`hover_chrome::apply_bar_layout`).
    pub(super) hover_chrome_bar: HoverChromeBar,
    /// Info panel context the hover wears, so pointer follow reserves the same room
    /// (`hover_chrome::apply_info_panel_layout`).
    pub(super) hover_info_panel: Option<hover_chrome::HoverInfoPanelContext>,
    /// Load replaces what is already on screen (page arriving for the standing hover), not a new
    /// preview; an upgrade never shows the spinner (`spinner_due`) and keeps the current frame at
    /// its own size until the page replaces it.
    pub(super) upgrade: bool,
    /// Wait is for an engine outside this side (Office/LibreOffice render, ImageMagick, PeaZip,
    /// Calibre — set by the loop for `awaiting_render`; see `awaiting_render` in the loader).
    ///
    /// WHY: an engine answers a file once, so a wait whose request was folded into one already in
    /// flight has no answer of its own; `OFFICE_RENDER_WAIT_SECS` caps waiting only while this is
    /// true, else the spinner would run forever. A video probe is marked too (loop construction)
    /// with `VIDEO_PROBE_TIMEOUT_SECS` as its first bound.
    pub(super) awaiting_engine: bool,
    /// Wait is for the browser engine's own window: an SVG document, a font specimen or a rendered
    /// HTML page (`MediaType::is_engine`), with `webview_preview::show` already issued. Standing
    /// down makes `webview_preview::can_draw` answer false for the path, so the failure notice
    /// (`take_failure_notice`) reads this flag instead.
    pub(super) engine_drawn: bool,
}

impl PendingLoad {
    /// Whether the spinner is due now: not already shown, not an upgrade, and elapsed time
    /// reached `spinner_delay` (`load_spinner_delay`; same delay for every wait kind).
    ///
    /// CONTRACT: an upgrade is never due — the frame on screen stays at its own size until the
    /// page replaces it.
    pub(super) fn spinner_due(&self) -> bool {
        !self.spinner_shown && !self.upgrade && self.started.elapsed() >= self.spinner_delay
    }

    /// Re-place the pending preview and its spinner for a moving pointer on `dpi`'s display.
    ///
    /// Recomputes from the stored `HoverPlacement`, chrome reserves and `work_area_at(cursor)`;
    /// never re-measures. Updates `room` to the cursor display's room. Returns which boxes changed
    /// so the loop moves the window only for the spinner and re-points an engine only for the
    /// preview.
    ///
    /// CONTRACT: spinner and preview are separate boxes — the spinner is always
    /// `waiting_placement`'s pointer-corner arc regardless of the preview box. Keyboard hover
    /// (`placement == None`) is a no-op returning both `false`.
    pub(super) fn follow_pointer(&mut self, cursor: POINT, dpi: u32) -> Followed {
        let mut followed = Followed {
            spinner: false,
            preview: false,
        };
        let Some(placement) = self.placement else {
            return followed;
        };

        let bounds = work_area_at(cursor.x, cursor.y);

        // The hand's display is the wait's display: crossing displays changes the room an engine
        // is asked for (`PendingLoad::room`).
        self.room = bounds.room();

        if let Some(layout) = compute_mouse_layout(cursor.x, cursor.y, placement, bounds, dpi) {
            let layout = hover_chrome::apply_bar_layout(layout, self.hover_chrome_bar, dpi);
            let layout = hover_chrome::apply_info_panel_layout(
                layout,
                bounds,
                self.hover_info_panel.as_ref(),
            );
            followed.preview = (layout.pos_x, layout.pos_y) != (self.pos_x, self.pos_y)
                || (layout.preview_w, layout.preview_h) != (self.width, self.height);
            if followed.preview {
                self.pos_x = layout.pos_x;
                self.pos_y = layout.pos_y;
                self.width = layout.preview_w;
                self.height = layout.preview_h;
            }
        }

        let waiting = waiting_placement(placement);
        if let Some(layout) = compute_mouse_layout(cursor.x, cursor.y, waiting, bounds, dpi) {
            followed.spinner = (layout.pos_x, layout.pos_y) != self.spinner_pos
                || layout.preview_w != self.spinner_side;
            if followed.spinner {
                self.spinner_pos = (layout.pos_x, layout.pos_y);
                self.spinner_side = layout.preview_w;
            }
        }

        followed
    }
}

/// Whether an engine answer naming another (older) generation still belongs to the standing wait:
/// the answer succeeded, it is for the hover's shown file, and the pending wait is an engine wait
/// on that same file (`awaiting_engine`).
///
/// WHY: an engine folds a same-file request made while it is already working on that file into
/// that work, so its answer names the earlier generation. Dropping it would leave the wait with no
/// answer and no cap, and the in-hand page/picture/listing would not show until a fresh hover.
/// Differs from the loop's `hovered` check (`ready_generation == current_generation && shown ==
/// path`) by not requiring the generation; the loop calls this only when `!hovered`.
pub(super) fn answer_belongs_to_the_wait(
    ready_path: &Path,
    ready_ok: bool,
    shown: Option<&Path>,
    pending: Option<&PendingLoad>,
) -> bool {
    ready_ok
        && shown == Some(ready_path)
        && pending.is_some_and(|pl| pl.awaiting_engine && pl.path == ready_path)
}
