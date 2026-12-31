//! File loaders: one per kind of file, each turning a file into `MediaData` for the layout to
//! place.
//!
//! Covers static/design/vector/raw/ImageMagick pictures, engine-drawn pages (Windows.Data.Pdf,
//! LibreOffice/CLI Office PDFs, Calibre book pages), Office tier pages, comic plates, text
//! pages, archive pages/listings, and the video placeholder frame.

use super::*;

/// Static picture loader: image-cache hit or decode via developed-raw / codec / `image` chain.
///
/// WHY cache-first: decode + resample is expensive on a file list the pointer sweeps repeatedly,
/// so a frame already built for this key is returned. `remember`: whether a newly built frame is
/// stored back in the image cache (lookup always runs).
pub(super) fn load_static_image(
    path: &PathBuf,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    remember: bool,
) -> Option<MediaData> {
    // Metadata snapshot read once: `orientation` fixes the drawn shape before box/cache key
    // (a sideways-stored picture asks for a portrait/landscape box accordingly); settings gate
    // EXIF/XMP orientation and ICC profile (`src/formats/metadata.rs::Settings`).
    let settings = crate::formats::metadata::Settings::current();
    let information = crate::formats::metadata::read(path);
    let orientation = information.orientation(&settings);
    let icc_profile = information.icc_profile(&settings).map(<[u8]>::to_vec);

    // Header size -> drawn size after orientation (`oriented_size` swaps w/h for 5..=8). This
    // sizes the layout box and the cache key; `None` means no header size, so decode still runs
    // at `(max_width, max_height)` and the frame is not cached.
    let dimensions = image_dimensions_with_header_check(path)
        .map(|(width, height)| crate::formats::metadata::oriented_size(width, height, orientation));

    // `.dds` gets `MediaType::Dds`: textures composite over `dds_background` (Background -> DDS)
    // instead of `image_background` (see `src/readers/dds_image.rs::is_dds_file` and
    // `src/formats/routing.rs::backdrop_of`). Everything else is `MediaType::StaticImage`.
    let kind = if dds_image::is_dds_file(path) {
        MediaType::Dds
    } else {
        MediaType::StaticImage
    };

    let cache_key = dimensions.map(|(width, height)| {
        let (target_width, target_height) =
            scale_dimensions(width, height, max_width, max_height, preview_scale);

        ImageCacheKey {
            path: path.to_path_buf(),
            version: file_version(path),
            width: target_width,
            height: target_height,
            metadata: settings.pixel_key(),
        }
    });

    if let Some(key) = cache_key.as_ref() {
        if let Some(frame) = image_cache_get(key) {
            return Some(static_image_media(frame, kind));
        }
    }

    // No header size -> no cache key: decode is still attempted at the max box (the decoder has
    // the last word on whether it is an image) and the frame is not stored. INVARIANT:
    // `picture_from_codec` receives the drawn box; it converts to the stored orientation box.
    let (box_width, box_height) = match cache_key.as_ref() {
        Some(key) => (key.width, key.height),
        None => (max_width, max_height),
    };

    // ORDER (first success wins):
    // 1. `src/readers/raw_preview.rs::developed_preview` — embedded preview of linear-RGB
    //    (non-Bayer) scanner raws only; `None` for every mosaic raw.
    // 2. `picture_from_codec` — WIC + `dds_image` + `webp_image` at the stored box; all-black raw
    //    decodes rejected.
    // 3. `decode_image_with_header_check` — `image` crate, magic-byte sniffed.
    // Camera-preview fallback (`load_raw_preview`) is NOT here: load_dispatch calls it after the
    // ImageMagick engine (`src/ui/preview_window/load_dispatch.rs::load_media_of_kind`).
    let decoded = crate::readers::raw_preview::developed_preview(path)
        .and_then(|img| {
            sized_picture(
                img,
                orientation,
                cache_key.as_ref(),
                max_width,
                max_height,
                preview_scale,
            )
        })
        .or_else(|| picture_from_codec(path, orientation, box_width, box_height))
        .or_else(|| {
            decode_image_with_header_check(path).and_then(|img| {
                sized_picture(
                    img,
                    orientation,
                    cache_key.as_ref(),
                    max_width,
                    max_height,
                    preview_scale,
                )
            })
        });

    let (mut pixels, target_width, target_height) = decoded?;

    // ICC conversion only when enabled; `wic_image::to_srgb` returns `None` for an identity
    // transform or failure, in which case the original pixels stay.
    if let Some(profile) = icc_profile.as_deref() {
        if let Some(converted) = wic_image::to_srgb(&pixels, target_width, target_height, profile) {
            pixels = converted;
        }
    }

    let frame = Arc::new(ImageFrame::new(pixels, target_width, target_height, 0));

    if remember {
        if let Some(key) = cache_key {
            image_cache_put(key, Arc::clone(&frame));
        }
    }

    Some(static_image_media(frame, kind))
}

/// Picture for `path` from the Windows codec or the app's own decoders (DDS/WebP), decoded at
/// the stored orientation box and turned/mirrored to the drawn orientation.
///
/// ORDER: gate `wic_image::is_codec_file`; `wic_image::decode` -> `dds_image::decode` ->
/// `webp_image::decode`. The drawn `(width, height)` is converted to the stored box via
/// `oriented_size` (the swap is symmetric for 5..=8) and `orient_bgra` turns the pixels to the
/// drawn shape.
///
/// CONTRACT: a raw extension (`formats::codecs::is_raw_extension`) whose decoded frame is all
/// black (`metadata::is_black`: BGR zero, alpha ignored) returns `None` — a quiet codec failure
/// rather than a dark picture, letting the later ImageMagick engine take its turn.
fn picture_from_codec(
    path: &Path,
    orientation: u8,
    width: u32,
    height: u32,
) -> Option<(Vec<u8>, u32, u32)> {
    if !wic_image::is_codec_file(path) {
        return None;
    }

    let (ask_width, ask_height) =
        crate::formats::metadata::oriented_size(width, height, orientation);
    let pixels = wic_image::decode(path, ask_width, ask_height)
        .or_else(|| dds_image::decode(path, ask_width, ask_height))
        .or_else(|| webp_image::decode(path, ask_width, ask_height))?;

    if crate::formats::codecs::is_raw_extension(path) && crate::formats::metadata::is_black(&pixels)
    {
        return None;
    }

    Some(crate::formats::metadata::orient_bgra(
        pixels,
        ask_width,
        ask_height,
        orientation,
    ))
}

/// Orient and fit a decoded picture to the box in BGRA (`width * height * 4` bytes).
fn sized_picture(
    img: image::DynamicImage,
    orientation: u8,
    cache_key: Option<&ImageCacheKey>,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> Option<(Vec<u8>, u32, u32)> {
    // Float HDR samples (EXR / Radiance HDR) become 8-bit RGBA first (`tone_mapped_image`);
    // `None` means the picture already holds levels and is left alone.
    let img = match tone_mapped_image(&img) {
        Some(toned) => image::DynamicImage::ImageRgba8(toned),
        None => img,
    };

    // Drawn shape = stored size with `oriented_size` applied. 8-bit variants resample through
    // the orientation in one pass (`resize_picture_oriented_to_bgra`) without a native-size
    // rotated copy; 16-bit and other unhandled variants fall back to `oriented_image` +
    // `resize_picture_to_bgra`. (Float EXR/HDR were tone-mapped to `ImageRgba8` above and take
    // the fast path.)
    let (stored_width, stored_height) = img.dimensions();
    let (orig_width, orig_height) =
        crate::formats::metadata::oriented_size(stored_width, stored_height, orientation);
    let (width, height) = match cache_key {
        Some(key) => (key.width, key.height),
        None => scale_dimensions(
            orig_width,
            orig_height,
            max_width,
            max_height,
            preview_scale,
        ),
    };

    // Same Triangle bytes as `resize_exact(..., Triangle)` + `into_rgba8` + RGBA->BGRA swap, but
    // without `image`'s `Rgba32FImage` float intermediate; output is already the BGRA the frame
    // is composed in (measurements in `src/ui/preview_window/picture_resize.rs` module doc).
    let bgra = match resize_picture_oriented_to_bgra(&img, orientation, width, height) {
        Some(bgra) => bgra,
        None => {
            let oriented = oriented_image(img, orientation);
            resize_picture_to_bgra(&oriented, width, height)
        }
    };
    Some((bgra, width, height))
}

/// Apply EXIF orientation to a decoded picture (fallback path for non-8-bit variants).
///
/// EXIF 2..=8: 2/4 mirror, 3 rotate 180, 6 rotate 90 CW, 8 rotate 270 CW; 5 (transpose) and 7
/// (transverse) have no `image` crate primitive and are composed as `rotate90().fliph()` /
/// `rotate90().flipv()`. `<= 1` or `> 8` is identity.
fn oriented_image(img: image::DynamicImage, orientation: u8) -> image::DynamicImage {
    match orientation {
        2 => img.fliph(),
        3 => img.rotate180(),
        4 => img.flipv(),
        5 => img.rotate90().fliph(),
        6 => img.rotate90(),
        7 => img.rotate90().flipv(),
        8 => img.rotate270(),
        _ => img,
    }
}

/// Design document preview: an already-drawn engine PDF page if present, else an embedded
/// picture, decoded into the layout box.
///
/// ORDER size: `design_dimensions` (`src/ui/preview_window/dimensions.rs`) — already-drawn
/// LibreOffice page (`libreoffice_render::rendered_page` -> `pdf_preview::page_dimensions`),
/// else `psd_image::is_psd_file` (extension `.psd`/`.psb`) -> `psd_image::dimensions`, else
/// `project_image::dimensions` -> `eps_image::dimensions`.
///
/// ORDER frame: image cache hit -> `libreoffice_render::rendered_page` (cache read only, no
/// launch/wait) -> `pdf_preview::render_first_page`; else `psd_image::decode` (when
/// `is_psd_file`), else `project_image::decode` -> `eps_image::decode` (project/EPS validate
/// their own headers; PSD/PSB is name-matched). GOTCHA: an engine page that exists but fails
/// to render returns `None` via `?` and does NOT fall back to the embedded readers.
///
/// Cache key uses `metadata: 0` (no metadata settings consulted) and stores only when
/// `remember`. Drawn over `design_background` and scaled by `design_scale` (already read by
/// `effective_preview_scale_of`; see `src/ui/preview_window/preview_scale.rs::scale_of_kind`).
pub(super) fn load_design_preview(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    remember: bool,
) -> Option<MediaData> {
    let (source_width, source_height) = design_dimensions(path)?;
    let (target_width, target_height) = scale_dimensions(
        source_width,
        source_height,
        max_width,
        max_height,
        preview_scale,
    );

    let key = ImageCacheKey {
        path: path.to_path_buf(),
        version: file_version(path),
        width: target_width,
        height: target_height,
        metadata: 0,
    };

    if let Some(frame) = image_cache_get(&key) {
        return Some(static_image_media(frame, MediaType::Design));
    }

    // Already-drawn engine page first (`rendered_page` is a cache read, no launch/wait).
    // `render_first_page` returns the drawn size fitted into the box, not the box itself, so
    // the frame is built from what was drawn. GOTCHA: `?` returns None on a render failure
    // instead of falling through to the embedded-picture readers below.
    let (pixels, width, height) = if let Some(page) = libreoffice_render::rendered_page(path) {
        pdf_preview::render_first_page(&page, target_width, target_height)?
    } else {
        let pixels = if psd_image::is_psd_file(path) {
            psd_image::decode(path, target_width, target_height)
        } else {
            project_image::decode(path, target_width, target_height)
                .or_else(|| eps_image::decode(path, target_width, target_height))
        }?;

        (pixels, target_width, target_height)
    };

    let frame = Arc::new(ImageFrame::new(pixels, width, height, 0));

    if remember {
        image_cache_put(key, Arc::clone(&frame));
    }

    Some(static_image_media(frame, MediaType::Design))
}

/// Render page 1 of an engine-produced PDF page into the layout box, as a frame of `kind`.
///
/// ORDER: `pdf_preview::page_dimensions` -> `scale_dimensions` box ->
/// `pdf_preview::render_first_page` (page 1 fitted with aspect; opaque BGRA + drawn size).
/// CONTRACT: no rendered-frame cache — `render_first_page` re-renders every call (`pdf_preview`
/// doc); only page dimensions are memoized (`PAGE_DIMENSIONS`, keyed by path + mtime + len).
pub(super) fn load_engine_page(
    page: &Path,
    kind: MediaType,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> Option<MediaData> {
    let (page_width, page_height) = pdf_preview::page_dimensions(page)?;
    let (target_width, target_height) = scale_dimensions(
        page_width,
        page_height,
        max_width,
        max_height,
        preview_scale,
    );
    let (pixels, width, height) =
        pdf_preview::render_first_page(page, target_width, target_height)?;

    Some(static_image_media(
        Arc::new(ImageFrame::new(pixels, width, height, 0)),
        kind,
    ))
}

/// First plate of a comic container, decoded and resized to the layout box (the comic half of
/// the Ebook kind; see `src/ui/preview_window/load_dispatch.rs::load_media_of_kind`).
///
/// ORDER: `comic_preview::dimensions` (plate header size) -> `scale_dimensions` box ->
/// `comic_preview::decode` (reads the plate out of the archive and resizes to the exact target
/// in one call; sync, no engine/wait). Returned as `MediaType::Comic`, drawn over
/// `image_background` (`src/formats/routing.rs::backdrop_of`).
pub(super) fn load_comic_page(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> Option<MediaData> {
    let (page_width, page_height) = comic_preview::dimensions(path)?;

    let (target_width, target_height) = scale_dimensions(
        page_width,
        page_height,
        max_width,
        max_height,
        preview_scale,
    );
    let pixels = comic_preview::decode(path, target_width, target_height)?;

    Some(static_image_media(
        Arc::new(ImageFrame::new(pixels, target_width, target_height, 0)),
        MediaType::Comic,
    ))
}

/// Draw a `calibre_render` book page into the layout box.
///
/// ORDER: `pdf_preview::book_page` picks the first page in `0..BOOK_PAGES_MAX` that is not a
/// single flat colour (all-flat falls back to page 0), then `render_book_page` fits that page's
/// own DIP size into `scale_dimensions(book.size)`. Returned as `MediaType::Calibre`. Why skip
/// flat pages: converted books often open on a one-colour cover. XREF: `pdf_preview::book_page`.
pub(super) fn load_book_page(
    page: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> Option<MediaData> {
    let book = pdf_preview::book_page(page)?;
    let (page_width, page_height) = book.size;

    let (target_width, target_height) = scale_dimensions(
        page_width,
        page_height,
        max_width,
        max_height,
        preview_scale,
    );
    let (pixels, width, height) = pdf_preview::render_book_page(page, target_width, target_height)?;

    Some(static_image_media(
        Arc::new(ImageFrame::new(pixels, width, height, 0)),
        MediaType::Calibre,
    ))
}

/// Hover page drawn by the engine beside Office (non-`MicrosoftOffice` engine), as
/// `MediaType::Office`; the `Document` arm's fallback after `load_office_preview`.
///
/// ORDER: `office_formats::page_engine(path)` (latched tray choice + availability) ->
/// `office_preview::engine_page_for(path, engine)` (existing readable cache page only;
/// unreadable page is forgotten there so the engine redraws) -> `load_engine_page`.
/// CONTRACT: `MicrosoftOffice` yields `None` from `engine_page_for` — the tier page is
/// `load_office_preview`'s. Nothing is converted or waited on: an undrawn document returns
/// `None` and the hover waits; the loop requests the page (`request_libre_render` /
/// `libre_render_is_due` in `src/ui/preview_window/engine_render.rs`). Pages are keyed by the
/// engine that drew them, so another engine's page is never read. Scale is the Document kind's
/// whichever engine drew it (`effective_preview_scale_of` -> `preview_scale::scale_of_kind`).
pub(super) fn load_engine_page_for_office(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> Option<MediaData> {
    let engine = office_formats::page_engine(path)?;
    let page = office_preview::engine_page_for(path, engine)?;
    load_engine_page(
        &page,
        MediaType::Office,
        max_width,
        max_height,
        preview_scale,
    )
}

/// Picture developed by the external ImageMagick engine, drawn as a still picture.
///
/// Nothing is converted or waited on here. ORDER:
/// 1. Image cache (`ImageCacheKey`: path + version + scaled box + metadata 0) — lookup only;
///    a hit answers a swept pointer with no engine.
/// 2. `imagemagick_render::take_developed` (one-shot in-hand PNG for the hover that asked)
///    else `imagemagick_render::read_page` (persisted page for later hovers); decoded from the
///    engine's PNG bytes via `decode_png` (magic-byte sniffed, `image_decode_limits` budget),
///    resized into the box (`resize_picture_to_bgra`), cached when `remember`.
/// 3. `None` — engine answer still pending; the hover replays when it lands
///    (`src/ui/preview_window/engine_render.rs::magick_render_is_due`).
///
/// Drawn over `image_background` and scaled as a picture (`MediaType::Magick` ->
/// `PreviewType::Magick` -> `scales.picture`; see `src/formats/routing.rs::backdrop_of`).
pub(super) fn load_magick_picture(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    cancel: &Arc<AtomicBool>,
    remember: bool,
) -> Option<MediaData> {
    // Developed PNG size (`imagemagick_render::dimensions`: header size fitted into the
    // requested room, not the source's own size) -> scaled target box; this keys the frame.
    let cache_key = match imagemagick_render::dimensions(path) {
        Some((width, height)) => {
            let (target_width, target_height) =
                scale_dimensions(width, height, max_width, max_height, preview_scale);

            Some(ImageCacheKey {
                path: path.to_path_buf(),
                version: file_version(path),
                width: target_width,
                height: target_height,
                metadata: 0,
            })
        }
        // No developed size yet -> no cache key; the frame will be built when the engine's
        // answer lands instead of being keyed by an unknown size.
        None => None,
    };

    if let Some(key) = cache_key.as_ref() {
        if let Some(frame) = image_cache_get(key) {
            return Some(static_image_media(frame, MediaType::Magick));
        }
    }

    // In-hand one-shot picture first (what a waiting hover asked for; another file's picture is
    // left untouched by `take_developed`), else the persisted page written for later hovers.
    let developed = match imagemagick_render::take_developed(path) {
        Some(developed) => developed,
        None => imagemagick_render::read_page(path)?,
    };
    if cancel.load(Ordering::Acquire) {
        return None;
    }

    let (target_width, target_height) = scale_dimensions(
        developed.width,
        developed.height,
        max_width,
        max_height,
        preview_scale,
    );
    // Undecodable page bytes: forget the persisted page so the file is developed again instead
    // of re-reading the same bad page on every hover.
    let Some(image) = decode_png(&developed.png) else {
        imagemagick_render::forget_page(path);
        return None;
    };
    let rgba = resize_picture_to_bgra(&image, target_width, target_height);
    let frame = Arc::new(ImageFrame::new(rgba, target_width, target_height, 0));

    if remember {
        if let Some(key) = cache_key {
            image_cache_put(key, Arc::clone(&frame));
        }
    }

    Some(static_image_media(frame, MediaType::Magick))
}

/// Camera's own embedded preview in a raw file: the last picture fallback when neither codec
/// nor ImageMagick engine developed the raw.
///
/// WHY last: a developed raw is the file at its best; the embedded camera preview is a finished
/// picture at camera quality/size (`src/readers/raw_preview.rs`). CONTRACT: `None` when
/// `raw_preview::preview` finds/decodes no candidate. Metadata settings (`orientation`,
/// `icc_profile`, `pixel_key`) apply as in `load_static_image`; returns `MediaType::StaticImage`.
pub(super) fn load_raw_preview(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    remember: bool,
) -> Option<MediaData> {
    let settings = crate::formats::metadata::Settings::current();
    let information = crate::formats::metadata::read(path);
    let orientation = information.orientation(&settings);
    let icc_profile = information.icc_profile(&settings).map(<[u8]>::to_vec);

    let img = crate::readers::raw_preview::preview(path)?;

    let (stored_width, stored_height) = (img.width(), img.height());
    let (width, height) =
        crate::formats::metadata::oriented_size(stored_width, stored_height, orientation);
    let (target_width, target_height) =
        scale_dimensions(width, height, max_width, max_height, preview_scale);

    let key = ImageCacheKey {
        path: path.to_path_buf(),
        version: file_version(path),
        width: target_width,
        height: target_height,
        metadata: settings.pixel_key(),
    };
    if let Some(frame) = image_cache_get(&key) {
        return Some(static_image_media(frame, MediaType::StaticImage));
    }

    let (mut pixels, frame_width, frame_height) = sized_picture(
        img,
        orientation,
        Some(&key),
        max_width,
        max_height,
        preview_scale,
    )?;

    if let Some(profile) = icc_profile.as_deref() {
        if let Some(converted) = wic_image::to_srgb(&pixels, frame_width, frame_height, profile) {
            pixels = converted;
        }
    }

    let frame = Arc::new(ImageFrame::new(pixels, frame_width, frame_height, 0));
    if remember {
        image_cache_put(key, Arc::clone(&frame));
    }
    Some(static_image_media(frame, MediaType::StaticImage))
}

/// Decode the engine's PNG bytes under the app's shared decode budget.
///
/// GOTCHA: format is sniffed from magic bytes (`with_guessed_format`), not pinned to PNG
/// despite the name; `image_decode_limits()` is applied; `None` on sniff/decode failure.
pub(super) fn decode_png(png: &[u8]) -> Option<image::DynamicImage> {
    let mut reader = image::ImageReader::new(std::io::Cursor::new(png))
        .with_guessed_format()
        .ok()?;
    reader.limits(image_decode_limits());

    reader.decode().ok()
}

/// Vector drawing preview: `.eps` embedded preview or `.wmf`/`.emf` metafile records replayed
/// into the layout box.
///
/// ORDER: size from `vector_dimensions`; cache hit first; decode order is
/// `metafile_image::decode` first when `metafile_image::is_metafile_name` (`.wmf`/`.emf`),
/// else `eps_image::decode` first, the other as fallback. Both inspect file bytes and return
/// `None` for a non-match. Metafile records replay at the target size (sharp at any size); an
/// EPS TIFF preview is resampled like a picture (`eps_image::decode`). Returned as
/// `MediaType::Vector`; cache key `metadata: 0`, stored only when `remember`.
pub(super) fn load_vector_preview(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    remember: bool,
) -> Option<MediaData> {
    let (source_width, source_height) = vector_dimensions(path)?;
    let (target_width, target_height) = scale_dimensions(
        source_width,
        source_height,
        max_width,
        max_height,
        preview_scale,
    );

    let key = ImageCacheKey {
        path: path.to_path_buf(),
        version: file_version(path),
        width: target_width,
        height: target_height,
        metadata: 0,
    };

    if let Some(frame) = image_cache_get(&key) {
        return Some(static_image_media(frame, MediaType::Vector));
    }

    let pixels = if metafile_image::is_metafile_name(path) {
        metafile_image::decode(path, target_width, target_height)
            .or_else(|| eps_image::decode(path, target_width, target_height))
    } else {
        eps_image::decode(path, target_width, target_height)
            .or_else(|| metafile_image::decode(path, target_width, target_height))
    }?;

    let frame = Arc::new(ImageFrame::new(pixels, target_width, target_height, 0));

    if remember {
        image_cache_put(key, Arc::clone(&frame));
    }

    Some(static_image_media(frame, MediaType::Vector))
}

/// Render page 1 of a PDF through the Windows built-in PDF engine (`Windows.Data.Pdf`;
/// `src/readers/pdf_preview.rs::render_first_page`).
///
/// ORDER: `page_dimensions` -> `scale_dimensions` box; missing dimensions fall back to
/// `DEFAULT_PAGE_WIDTH x DEFAULT_PAGE_HEIGHT` (A4 at 96 DPI). Returns `MediaType::Pdf`.
pub(super) fn load_pdf_first_page(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> Option<MediaData> {
    let (page_width, page_height) = pdf_preview::page_dimensions(path).unwrap_or((
        pdf_preview::DEFAULT_PAGE_WIDTH,
        pdf_preview::DEFAULT_PAGE_HEIGHT,
    ));
    let (target_width, target_height) = scale_dimensions(
        page_width,
        page_height,
        max_width,
        max_height,
        preview_scale,
    );

    let (pixels, width, height) =
        pdf_preview::render_first_page(path, target_width, target_height)?;

    let frame = ImageFrame::new(pixels, width, height, 0);

    Some(MediaData {
        frames: vec![Arc::new(frame)],
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::Pdf,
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

/// Render the Office tier's kept page for a `Document` into the layout box.
///
/// CONTRACT: size is `office_preview::measure` (fallback
/// `office_formats::default_page_size`); `office_preview::render` reads only the tier's page
/// when `office_formats::page_engine(path) == Some(MicrosoftOffice)`
/// (`office_preview::usable_page`), so this loader never reads an engine-beside-Office page
/// (`load_engine_page_for_office` does). No page yet -> `None`; the loop requests it via
/// `src/ui/preview_window/engine_render.rs::request_office_render` (`office_render_is_due`)
/// and the hover replays when it lands.
///
/// `cancel` is checked at the top of `office_preview::render` (`Acquire`). Aspect: PDF tier
/// pages fit the box preserving aspect (`pdf_preview::fit_page`); workbook PNG/BMP rasters
/// resize to the exact box (layout derives the box from `measure`, same aspect).
pub(super) fn load_office_preview(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    cancel: &Arc<AtomicBool>,
) -> Option<MediaData> {
    let (source_width, source_height) =
        office_preview::measure(path).unwrap_or_else(|| office_formats::default_page_size(path));
    let (target_width, target_height) = scale_dimensions(
        source_width,
        source_height,
        max_width,
        max_height,
        preview_scale,
    );

    let (pixels, width, height) =
        office_preview::render(path, target_width, target_height, Some(cancel))?;

    let frame = ImageFrame::new(pixels, width, height, 0);

    Some(MediaData {
        frames: vec![Arc::new(frame)],
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::Office,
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

/// Paint a text file into `width x height` at line 0, full-mode-aware.
///
/// Unlike an image, text is not scaled to the box: glyph size is a fixed share of the
/// display's `screen_height` (`TextMetrics::for_screen_height`), and `width`/`height` decide
/// how many lines/columns fit. `dpi` and `screen_height` are carried into `TextPreviewState`.
/// CONTRACT: `None` when `text_preview::render_scrolled` refuses (empty/unreadable/zero box).
pub(super) fn load_text_preview(
    path: &Path,
    width: u32,
    height: u32,
    dpi: u32,
    screen_height: u32,
    options: TextPreviewOptions,
) -> Option<MediaData> {
    let frame =
        text_preview::render_scrolled(path, 0, width, height, screen_height, options, None, None)?;

    Some(painted_text_media(
        path,
        frame,
        options,
        dpi,
        screen_height,
        MediaType::Text,
    ))
}

/// Build `MediaData` for a painted text frame; in `options.full_mode` also builds the
/// `TextPreviewState` shared by text files and pinned archive listings (`load_archive_preview`).
///
/// `media_type` is the caller's (e.g. `Text`, `Archive`, `Peazip`) and is kept as-is.
pub(super) fn painted_text_media(
    path: &Path,
    frame: text_preview::TextFrame,
    options: TextPreviewOptions,
    dpi: u32,
    screen_height: u32,
    media_type: MediaType,
) -> MediaData {
    // Full-mode pages keep state even when not scrollable: the pointer rests on them, text is
    // selectable, and a fitting page is simply one that cannot scroll.
    let state = options.full_mode.then(|| TextPreviewState {
        path: path.to_path_buf(),
        options,
        dpi,
        screen_height,
        width: frame.width,
        height: frame.height,
        first_line: frame.first_line,
        visible_lines: frame.visible_lines,
        scrollable_lines: frame.scrollable_lines,
        scrollbar: frame.scrollbar,
        dragging: false,
        lines: frame.lines,
        selection: None,
        selecting: false,
        // Newly drawn page: no focus and no caret (`focused: false`, `caret: None`). A press in
        // the page sets both; a blinking caret in an untouched window would look like an active
        // field (see `src/ui/preview_window/text_caret.rs::page_has_focus`).
        focused: false,
        caret: None,
        caret_goal: None,
        caret_blink: text_find_field::CaretBlink::default(),
        pending_caret: Vec::new(),
        word_drag: None,
        click_run: None,
        drag_pointer: None,
        find: FindState::default(),
    });

    let frame = ImageFrame::new(frame.pixels, frame.width, frame.height, 0);

    MediaData {
        frames: vec![Arc::new(frame)],
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type,
        stream_cancel: None,
        video_process: None,
        loading_start: None,
        text_state: state,
        audio_scale: None,
        animation: AnimationPlayback::default(),
        paused: false,
        shown_for_the_hand: None,
    }
}

/// Load an archive page: hover renders the capped painted tree; pinned mode loads the
/// uncapped listing as a full-mode text page.
///
/// `media_type` is caller-chosen: `MediaType::Archive` for archives this app read,
/// `MediaType::Peazip` for engine-listed archives; the listing/cache is the same for both
/// (`src/text/archive_preview.rs`).
///
/// ORDER pinned (`pinned()` true): `archive_preview::listing_text(path)?` -> cancel check ->
/// `text_preview::register_listing_text(path, text)` -> `text_preview::render_scrolled(...,
/// current_text_options(), ...)` (scrollbar, selection, caret, find bar) -> cancel check ->
/// `painted_text_media`. GOTCHA: pinned path ignores `options` and reads
/// `current_text_options()` (`full_mode = pinned()`). Hover: `archive_preview::render(path,
/// width, height, screen_height, options)?` (tree capped at 100 rows, `MAX_ROWS` in
/// `src/text/archive_preview.rs`) -> cancel check -> one `ImageFrame` `MediaData`.
#[allow(clippy::too_many_arguments)] // The box, the display's scales and the options the page is drawn with.
pub(super) fn load_archive_preview(
    path: &Path,
    width: u32,
    height: u32,
    dpi: u32,
    screen_height: u32,
    options: ArchivePreviewOptions,
    media_type: MediaType,
    cancel: &AtomicBool,
) -> Option<MediaData> {
    if pinned() {
        let text_options = current_text_options();
        let text = archive_preview::listing_text(path)?;
        if cancel.load(Ordering::Acquire) {
            return None;
        }
        text_preview::register_listing_text(path, text);
        let frame = text_preview::render_scrolled(
            path,
            0,
            width,
            height,
            screen_height,
            text_options,
            None,
            None,
        )?;
        if cancel.load(Ordering::Acquire) {
            return None;
        }
        return Some(painted_text_media(
            path,
            frame,
            text_options,
            dpi,
            screen_height,
            media_type,
        ));
    }

    let (pixels, width, height) =
        archive_preview::render(path, width, height, screen_height, options)?;
    if cancel.load(Ordering::Acquire) {
        return None;
    }

    Some(MediaData {
        frames: vec![Arc::new(ImageFrame::new(pixels, width, height, 0))],
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type,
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

/// Build the placeholder frame for a video hover and pick its `MediaType`.
///
/// No thumbnail extraction happens here: the frame is a uniform dark-gray rectangle
/// (`vec![40u8; w*h*4]`, all BGRA channels 40) sized to `scale_dimensions(geometry.width,
/// geometry.height)` while the chosen player draws the film.
pub(super) fn load_video_thumbnail(
    path: &PathBuf,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> Option<MediaData> {
    // ORDER: `video_route` (`src/ui/preview_window/video_hw.rs::video_route`) settles the engine
    // once here. `MediaEngine` = Windows media engine into this app's own window (`native` true
    // -> `MediaType::NativeVideo`); `Ffplay`/`Mpv` = external player window (`MediaType::Video`);
    // `NoPreview` = nothing on this machine plays it -> `None` (no preview and no placeholder).
    // `NoPreview` is what `[ffmpeg]` names yield with no FFmpeg installed, and what `[video]`
    // names yield once the media engine declines the file.
    let native = match video_route(path) {
        VideoRoute::MediaEngine => true,
        VideoRoute::Ffplay | VideoRoute::Mpv => false,
        VideoRoute::NoPreview => return None,
    };

    let geometry = match probe_video_geometry(path) {
        ProbedGeometry::Measured(geometry) => geometry,
        // Unmeasurable on the native route: the media engine cannot open the file either,
        // so drop the preview rather than show a 16:9 box nothing will draw into (mirrors
        // `src/ui/preview_window/dimensions.rs::video_box`).
        ProbedGeometry::Unmeasurable if native => return None,
        // Unmeasurable on a non-native route (`Ffplay` or `Mpv`): keep the legacy 16:9 fallback
        // box (1920x1080) so the external player gets a window rather than no preview.
        ProbedGeometry::Unmeasurable => VideoGeometry {
            width: 1920,
            height: 1080,
            frame_width: 1920,
            frame_height: 1080,
            crop: None,
            duration: None,
            // Unknown subtitle streams answer like a file known to have none: count 0 makes
            // `SubtitleStreams::chosen()` return `None`, so `video_launch::subtitle_filter`
            // names no track (see `video_subtitles`; GOTCHA: `-sst` is inert on this build,
            // see `src/ui/preview_window/video_launch.rs` module doc).
            subtitles: SubtitleStreams::default(),
            // No sidecar: finding one walks the film's folder (`video_launch::sidecar_for`),
            // and this box is built here without a readable header; the launch reads
            // `VideoGeometry::sidecar` rather than walking the folder.
            sidecar: None,
            // No extraction ran for an unreadable header: no copied track files, no failed
            // pass (`subtitle_files::resolve`).
            derived: None,
            // Codec lists come from a header read (`subtitle_files::request_extraction`),
            // which never ran for this unreadable box.
            subtitle_codecs: Vec::new(),
            attachment_codecs: Vec::new(),
            subtitle_extraction_failed: false,
        },
    };

    let (target_width, target_height) = scale_dimensions(
        geometry.width,
        geometry.height,
        max_width,
        max_height,
        preview_scale,
    );

    // Placeholder frame: uniform dark gray (`40` in every BGRA channel) while the player
    // draws; same fill as `load_dispatch.rs::load_model_preview`'s waiting frame.
    let placeholder_pixels = vec![40u8; (target_width * target_height * 4) as usize];

    let frame = ImageFrame::new(placeholder_pixels, target_width, target_height, 0);

    Some(MediaData {
        frames: vec![Arc::new(frame)],
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: if native {
            MediaType::NativeVideo
        } else {
            MediaType::Video
        },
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
