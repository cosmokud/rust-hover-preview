//! One loader per kind of file, each answering a room with a `MediaData`: pictures, engine
//! drawings, comics, vectors, documents, text, archives and a film's first frame.

use super::*;

/// Load a static image (JPG, PNG, BMP, static WebP, etc.)
///
/// Decoding one costs a full decode, a resample and two whole-buffer conversions,
/// and a file list is a place a pointer is swept back and forth over, so a frame
/// that has already been built is handed back rather than built again.
pub(super) fn load_static_image(
    path: &PathBuf,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    remember: bool,
) -> Option<MediaData> {
    // What the file says about itself, read once: the orientation is a fact about how the
    // samples are stored, so it has to be known before the box is chosen - a picture stored
    // sideways is a portrait file asking for a landscape box. The settings are the user's,
    // and only the families they enabled are applied.
    let settings = crate::formats::metadata::Settings::current();
    let information = crate::formats::metadata::read(path);
    let orientation = information.orientation(&settings);
    let icc_profile = information.icc_profile(&settings).map(<[u8]>::to_vec);

    // The header carries the image's own size, which is what the layout and the resample
    // are computed from, so it is read first: it names the box the frame would be decoded
    // into, and so the key that frame is held under. It is the size as drawn, after the
    // orientation: that is the shape the layout has to place.
    let dimensions = image_dimensions_with_header_check(path)
        .map(|(width, height)| crate::formats::metadata::oriented_size(width, height, orientation));

    // A texture is a picture to everything below this line, and a kind of its own to what
    // draws it: what a `.dds` preview is composited over is the tray's texture backdrop
    // rather than a picture's (see the `Background` submenu and `dds_image`).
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

    // A header that would not report its dimensions is not a reason to refuse the file:
    // the decoder has the last word on whether it is an image at all, and a frame measured
    // this way is simply not held.
    let (box_width, box_height) = match cache_key.as_ref() {
        Some(key) => (key.width, key.height),
        None => (max_width, max_height),
    };

    // Three readers, in the order the chain has them: the codec Windows has (and this app's
    // own decoders for what it does not), then the decoder this app carries, then - for a
    // camera raw nothing would develop - the picture the camera itself put in the file.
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

    // The embedded profile is the file's statement about what its numbers mean; the
    // conversion to sRGB is the one thing a preview can do with it that is not an edit.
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

/// The picture the Windows codec - or one of this app's decoders for the shapes it does not
/// read - gives a file, at the stored shape and turned the right way up.
///
/// The codec is asked for the stored box, which is the drawn box with the orientation
/// undone, and the turn is applied to the pixels it hands back. A raw developed to a frame
/// of nothing is a codec that failed quietly rather than a picture of the dark: no sensor
/// reading is all-zero, and saying so here is what lets the engine behind this reader have
/// its turn.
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

/// A decoded picture turned the right way up and fitted to the box, in BGRA.
fn sized_picture(
    img: image::DynamicImage,
    orientation: u8,
    cache_key: Option<&ImageCacheKey>,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> Option<(Vec<u8>, u32, u32)> {
    // A picture whose samples are light rather than levels - an EXR, a Radiance HDR - is
    // brought into eight bits before anything else is done with it; see `tone_mapped_image`.
    let img = match tone_mapped_image(&img) {
        Some(toned) => image::DynamicImage::ImageRgba8(toned),
        None => img,
    };

    // The shape it is drawn at is the stored shape with the orientation's turn applied; the
    // 8-bit road resamples through that turn in one pass, without a native-size rotated copy.
    // A picture whose samples are 16-bit or float is turned and resampled the old way.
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

    // The same Triangle resampling `img.resize_exact(..., Triangle)` gave, without the
    // `Rgba32FImage` of `source_width × target_height` that put a 24 MP preview's peak at 209 MB
    // for an 11.9 MB frame; the result is already the BGRA the frame is composed in (see
    // `picture_resize`).
    let bgra = match resize_picture_oriented_to_bgra(&img, orientation, width, height) {
        Some(bgra) => bgra,
        None => {
            let oriented = oriented_image(img, orientation);
            resize_picture_to_bgra(&oriented, width, height)
        }
    };
    Some((bgra, width, height))
}

/// A decoded picture turned the way its EXIF orientation says it is stored.
///
/// The eight values are the EXIF table's: four that keep the shape (a mirror, a half turn,
/// both) and four that swap the sides. 5 and 7 are the two the table calls transposed and
/// transversely transposed, which is a quarter turn composed with one mirror; the `image`
/// crate has no named operation for either, so they are spelled as the two steps they are.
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

/// The picture a design document is previewed from.
///
/// Three answers, in one order. Where an engine is installed the document itself is drawn
/// by it — `libreoffice_render` — and what comes back is a page, sharp at whatever size the
/// preview is shown at. Behind it are the pictures these formats keep of their own work,
/// which is what a machine without the engine is answered with, and what a document the
/// engine cannot read is answered with as well: the planar merged picture Photoshop writes
/// at the end of a file, decoded by `psd_image`, and the picture a project container, a
/// CorelDRAW document or a PostScript one holds, read by `project_image`, `cdr_image` and
/// `eps_image`. Which of those is asked is settled by the file's own header rather than by
/// its name, and each hands back the picture decoded into the box the layout planned rather
/// than at the size it is — which for a layered document can be enormous, and is why the
/// box is what is asked for rather than the size.
///
/// Everywhere else a design preview is a frame of this app's own: it is composed like a
/// picture, held in the image cache like one under the size it was made for, drawn over the
/// backdrop the tray keeps for this kind — `design_background`, a setting of its own — and
/// laid out at the share of the display `design_scale` names, which is what
/// `effective_preview_scale` has already read by the time this is called.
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

    // The page the engine drew comes first, where there is one; the readers below are the
    // fallback for a machine without the engine and for a document it has not drawn — a
    // name this list and the `[libre]` list both hold is drawn by the engine, and this is
    // only reached for one of those where these previews are what is being asked for. What
    // the engine drew comes back at the size the page fitted into the box rather than at
    // the box, so the frame is built from what was drawn.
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

/// The page a render engine drew for a document, as a frame of `kind`.
///
/// What the engine hands back is a PDF, and this is the whole of what is asked of it: the
/// page's own size, the box the layout would place that size in, and page 1 rendered into
/// it — drawn at the size it is shown at rather than scaled up from a picture, which is the
/// reason a document an engine drew is worth asking for at all. The pages are cached by the
/// PDF path itself, under the size they were drawn at.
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

/// The first plate of a comic, drawn into the box the layout measured it for.
///
/// It is `load_pdf_first_page` for a book that is a container rather than a document: what is drawn
/// is a picture that is already in the file, decoded at the size the box asks for and composited
/// over the backdrop the book kind is drawn over. Nothing is waited on and nothing is converted —
/// the plate is read out of the archive, decoded and scaled in one go — so this is the one book of
/// the kind whose preview is made on the side that shows it.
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

/// The page a converted book is drawn from, drawn into the box the layout measured it for.
///
/// It is `load_engine_page` for the one engine whose page is a whole book rather than a page of a
/// document: what is drawn is the first page of that book which says anything about it, and the box
/// is that page's own size, so a book whose first page is a cover of one colour is previewed from
/// the page behind it rather than as the colour (see `pdf_preview::book_page`).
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

/// The page the render engine has drawn for an Office document — the fallback for a document
/// whose own application is not installed, and the page itself where the tray has asked the
/// engine for every Office document. Shown as the Office document it is either way.
///
/// Nothing is converted here, and nothing is waited on: a document the engine has not drawn
/// yet is answered with nothing, which is the wait the hover is already in — the loop has
/// asked the engine for the page, and the hover is replayed when it lands (see
/// `libre_render_is_due`). The page that *is* there is read at the share the layout measured
/// it for, and that share is the Office kind's: the file is what it is whichever engine drew
/// it (see `effective_preview_scale`).
///
/// A page the engine drew while it was the one being asked is not read once the choice is the
/// application's: a page is what the engine that is drawn by is asked for, and a document the
/// application is drawing is not shown the other engine's page until it is ready (see
/// `office_formats::page_engine`). And a page that cannot be read is a miss here too: it is
/// given up by `engine_page_for`, so the engine in force draws the document again rather
/// than the hover being answered with nothing for good (see `office_preview`).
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

/// The picture the ImageMagick engine developed for a file, drawn as the picture it is.
///
/// Nothing is converted here, and nothing is waited on. Three things answer a hover in the
/// order they are worth asking:
///
/// * the frame this app has already built for this file at this box, which is the image cache
///   every other picture is kept in — a hit costs a lookup and no engine at all, which is what
///   a pointer swept back and forth over a folder of raws is answered with;
/// * the picture the engine developed, which is what the frame is built from: the one held in
///   the engine's hand for the hover that asked, or the page it wrote down for the hovers after
///   it — decoded from the bytes the engine wrote the picture as rather than from the source
///   file, resampled into the box the layout planned, and held in that same cache under the
///   file, its version and that box;
/// * and nothing at all, which is the wait the hover is already in — the loop has asked the
///   engine for the picture, and the hover is replayed when the answer lands (see
///   `magick_render_is_due`).
///
/// What the frame is composited over is `image_background` and what share of its own size it
/// is drawn at is the picture's, because that is what it is: a picture of this app's, in the
/// format a frame is composed in, held like any other.
pub(super) fn load_magick_picture(
    path: &Path,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
    cancel: &Arc<AtomicBool>,
    remember: bool,
) -> Option<MediaData> {
    // The size the engine developed this file at — which is the picture's own size rather
    // than the file's, since what the engine writes is a picture fitted into the room — and
    // what the frame is keyed by, together with the box it is drawn in.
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
        // A file the engine has developed nothing for is a file with no size to key a frame
        // by: what is coming is the engine's answer, and the frame it is drawn as is built
        // from that answer rather than placed in the cache under a size nothing knows.
        None => None,
    };

    if let Some(key) = cache_key.as_ref() {
        if let Some(frame) = image_cache_get(key) {
            return Some(static_image_media(frame, MediaType::Magick));
        }
    }

    // The picture the engine developed: the one in its hand, which is what a hover that asked
    // for it is waiting for — a hover that has moved on leaves it where it is, since what it is
    // waiting for is its own replay — or the page it wrote for the hovers after that one, which
    // is every hover since a restart.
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
    // A page that is there but does not decode is not a picture: it is given up, so that the
    // file behind it is developed again rather than read into the same nothing on every hover.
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

/// The picture the camera itself put in a raw, when neither the codec nor the engine could
/// develop it.
///
/// It is the last answer of the picture chain, and deliberately after the engine: a
/// developed raw is the file at its best, and the camera's preview is a finished picture at
/// the camera's own quality and size. `None` is a raw with no preview this reader can find,
/// which is the one case left with no picture at all.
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

/// The picture the engine wrote, decoded from the bytes it wrote it as — under the budget
/// every other decode of this app is answered under, and with the format asked for rather
/// than taken on trust.
pub(super) fn decode_png(png: &[u8]) -> Option<image::DynamicImage> {
    let mut reader = image::ImageReader::new(std::io::Cursor::new(png))
        .with_guessed_format()
        .ok()?;
    reader.limits(image_decode_limits());

    reader.decode().ok()
}

/// The drawing a vector file is previewed from.
///
/// Two readers answer for these files and both hand back a frame of the same kind: the
/// records an `.eps` carries, and the records a `.wmf` or an `.emf` is. Both ask the file
/// itself what it is rather than trusting its name, so which is asked first is only a
/// question of which is cheaper to turn down — the metafile reader is asked first for the
/// two names it is written as, and the encapsulated PostScript reader first for everything
/// else, since either of them refuses a file that is not its own after a header.
///
/// What comes back is the drawing replayed at the box the layout planned rather than a
/// picture resampled into it, which is what makes a preview of one sharp at any size the
/// display has. A file carrying a picture instead — a TIFF preview, which is what some
/// writers leave in an `.eps` — is resampled the way every other picture is.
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

/// Render the first page of a PDF through the PDF engine built into Windows.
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

/// Render a page of an Office document into the box the layout planned.
///
/// One source, and it is one this side reads rather than produces: the page the render tier
/// is holding in memory for the document — drawn by Office itself, or by the render engine
/// beside it where the document's own application is not installed, and shown under this
/// kind either way. A document with no page yet is answered with nothing, which is the wait
/// the hover is in, and the page is asked for by the loop the moment the hover is up (see
/// `request_office_render` and `libre_render_is_due`). The source's own aspect ratio is
/// preserved inside the box, so a page that is not the shape the layout assumed is
/// letterboxed instead of stretched.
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

/// Render a text file into the box the layout planned for it.
///
/// Unlike an image, text is not scaled to the box: the font is a fixed size,
/// a share of the display's screen height, and the box decides how many lines and
/// columns are shown. That is why the caller hands over the planned preview size
/// rather than the free space around the cursor — the two are the same thing to
/// this renderer, and using the planned size keeps the painted frame and the
/// window in step.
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

/// A painted text frame as media: the frame, and its state in full mode.
///
/// The one construction both pages of text share — a file's own text and an archive's
/// listing worked in as text (see `load_archive_preview`) — so the state a selection,
/// a caret and a find bar live in is built in one place however the page was read.
pub(super) fn painted_text_media(
    path: &Path,
    frame: text_preview::TextFrame,
    options: TextPreviewOptions,
    dpi: u32,
    screen_height: u32,
    media_type: MediaType,
) -> MediaData {
    // Any text preview in full mode keeps its state, scrollable or not: the
    // pointer rests on it, its text can be selected, and a document that happens to
    // fit is simply one that cannot be scrolled.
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
        // A page that has just been drawn has no caret and no focus: the first press in the page puts
        // both down, and a bar blinking in a window nobody has worked in would be a field nobody has
        // clicked into (see `text_caret::page_has_focus`).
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

/// Load an archive's contents as a page of its own, the way a text preview is
/// loaded: measured first, then painted into exactly the box the layout planned.
///
/// Which kind the page comes out as is the caller's to say, because the same page is drawn for
/// two of them: an archive this app read itself is shown under `Archives`, and one an engine
/// listed under `Peazip` — the same reader of the same listing and the same painted frame, with
/// only the gate over the preview on screen differing between them.
///
/// **A pin works in the listing the way it works in a page of text.** A hover is a card to
/// glance at — the painted tree, capped at a hundred rows — but a pin is where a reader
/// stays, so a pinned archive is loaded as a page of text in full mode: the listing as
/// lines (`archive_preview::listing_text`, registered as this path's document, see
/// `text_preview::register_listing_text`), painted by the text page's own layout with its
/// scrollbar, its selection, its caret and its find bar, exactly as a text file's pin is.
/// The kind stays the caller's — an archive is an archive in the pin's walk and chrome —
/// and only the page it is drawn as changes with the pin, the way a text file's does
/// (see `current_text_options`).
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

/// Extract video thumbnail using ffmpeg and create frames for preview
pub(super) fn load_video_thumbnail(
    path: &PathBuf,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> Option<MediaData> {
    // Which engine plays this file is settled here, once, and everything below follows from it:
    // the media engine Windows has draws it into this app's own window, and FFmpeg's player or mpv
    // draws it in a window of its own (see `media_engine_plays`). The third answer is what this arm
    // is — a file nothing on this machine will play has no preview at all, which is the whole of
    // what a name only `[ffmpeg]` carries means on a machine with no FFmpeg, and what a name of
    // `[video]` means there once the engine has turned the file down. A box nothing would ever be
    // drawn into is not a preview, and the load that returned nothing is the branch that takes
    // the window down rather than one that fills it with a placeholder.
    let native = match video_route(path) {
        VideoRoute::MediaEngine => true,
        VideoRoute::Ffplay | VideoRoute::Mpv => false,
        VideoRoute::NoPreview => return None,
    };

    let geometry = match probe_video_geometry(path) {
        ProbedGeometry::Measured(geometry) => geometry,
        // No geometry, and the engine that would play the file cannot open it either: a
        // file this machine has no reader for is answered with no preview rather than with
        // a 16:9 box nothing would be drawn into.
        ProbedGeometry::Unmeasurable if native => return None,
        // FFmpeg is the one that would play it, so the box the layout uses is the one it
        // has always used for a file ffprobe could not measure.
        ProbedGeometry::Unmeasurable => VideoGeometry {
            width: 1920,
            height: 1080,
            frame_width: 1920,
            frame_height: 1080,
            crop: None,
            duration: None,
            // A file nothing could read is a file whose subtitle streams are unknown, which is
            // answered the same way as a file known to have none: the player is told nothing,
            // because a `-sst` guessed at is a specifier it may refuse outright (see
            // `video_subtitles`).
            subtitles: SubtitleStreams::default(),
            // And no sidecar either, which is the same answer for the same reason: this box is
            // built here rather than read out of the cache, and the only thing that answers the
            // question — the folder beside the film — is a read this thread has no reason to make
            // for a file nothing could read in the first place (see `video_sidecar`).
            sidecar: None,
            // And nothing derived either, for the same reason once more: no extraction runs for
            // a film nothing could read, so there are no small files and no pass to have failed
            // (see `subtitle_files`).
            derived: None,
            // And nothing this box's launch could ask for a copy from: the codec names come out
            // of a header read, and this box is built for a file whose header could not be read
            // at all (see `subtitle_files::request_extraction`).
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

    // Create a placeholder frame (dark gray) while video plays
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
