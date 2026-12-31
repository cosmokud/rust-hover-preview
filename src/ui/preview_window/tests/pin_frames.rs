use super::*;

/// A band tall enough for `resample_threads` to split across threads (floor 32 rows/thread) is scaled row-for-row, writing only the band's rows.
///
/// CONTRACT: source and band are the same size with `exact == frame`, so 1:1 sampling reproduces each source row (`row * 4`) in surface rows `origin_y..origin_y + height`; rows outside the band stay untouched.
/// GOTCHA: sampler rows and `BandTarget::frame` are band-local while the destination is offset by `BandTarget::origin_y`; feeding surface rows as frame rows shifts the picture by `origin_y` (wrong row, not an empty band).
#[test]
fn a_band_tall_enough_to_split_is_scaled_row_for_row_where_the_band_is() {
    let (width, height) = (4u32, 80u32);
    let (band_height, origin_y) = (64u32, 8u32);
    assert!(
        resample_threads(band_height as usize) > 1,
        "a band of {band_height} rows is one the sampler splits across threads"
    );

    let source_height = band_height;
    let mut media = Vec::new();
    for row in 0..source_height {
        for _ in 0..width {
            media.extend_from_slice(&[row as u8 * 4, row as u8 * 4, row as u8 * 4, 255]);
        }
    }

    let surface = DibSurface::create(width, height).expect("a surface to scale into");
    let out =
        unsafe { std::slice::from_raw_parts_mut(surface.bits(), (width * height * 4) as usize) };

    resample_into_band(
        &media,
        (width, source_height),
        (width, band_height),
        // Never reached: `opaque` takes SAMPLE_OPAQUE and ignores the backdrop.
        TransparentBackground::Black,
        true,
        BandTarget {
            out,
            width,
            origin_y,
            height: band_height,
            frame: (0, 0, width as i32, band_height as i32),
            exact: (0.0, 0.0, width as f32, band_height as f32),
        },
    );

    for row in 0..height as usize {
        let in_the_band =
            (origin_y as usize..origin_y as usize + band_height as usize).contains(&row);
        let line = &out[row * width as usize * 4..(row + 1) * width as usize * 4];

        if !in_the_band {
            assert_eq!(
                line,
                vec![0u8; width as usize * 4],
                "row {row} is outside the band and is nothing at all"
            );
            continue;
        }

        let source_row = (row - origin_y as usize) as u8 * 4;
        for pixel in line.as_chunks::<4>().0 {
            assert_eq!(
                pixel,
                &[source_row, source_row, source_row, 255],
                "row {row} is row {} of the picture",
                row - origin_y as usize
            );
        }
    }
}

/// `resample_into_band` samples through `BandTarget::exact` (sub-pixel place), not the whole-pixel `frame` box.
///
/// WHY: the sampler is the resize-drag/zoom road; a grid read off `frame` puts a picture drawn at a fractional place (`PinZoom::picture_place`) a fraction of a pixel off and makes zoom/pan step on the pixel grid.
#[test]
fn a_frame_drawn_at_a_size_of_its_own_is_sampled_through_the_place_it_really_lands_on() {
    // Picture: two columns, black then white, drawn 2x into a 4-column band with left edge at 0.25.
    // Worked example: column i samples source at `(i + 0.25) / 2 - 0.5` -> 0.125 / 0.625 / 1.125 for
    // columns 1..3 (column 0 clamps to source 0): grey 0, 32, 159, 255. The whole-pixel box alone
    // samples 0.25 and 0.75 -> 64 and 191 on columns 1 and 2. End-to-end paint version:
    // `a_picture_the_wheel_has_taken_past_its_window_is_drawn_where_the_zoom_says_it_is`
    // (`PinZoom::picture_place`).
    let picture = [0u8, 0, 0, 255, 255, 255, 255, 255];
    let mut out = vec![0u8; 4 * 4];

    resample_into_band(
        &picture,
        (2, 1),
        (4, 1),
        TransparentBackground::Black,
        true,
        BandTarget {
            out: &mut out,
            width: 4,
            origin_y: 0,
            height: 1,
            frame: (0, 0, 4, 1),
            exact: (0.25, 0.0, 4.0, 1.0),
        },
    );

    let grey = |column: usize| out[column * 4];
    for (column, wanted) in [(0usize, 0u8), (1, 32), (2, 159), (3, 255)] {
        assert!(
            grey(column).abs_diff(wanted) <= 1,
            "column {column} of the band is the picture sampled where it really begins: {} against {wanted}",
            grey(column)
        );
    }
}

#[test]
fn a_frame_of_another_size_is_sampled_into_the_band_it_is_drawn_in() {
    fn band(
        frame: &[u8],
        source: (u32, u32),
        size: (u32, u32),
        background: TransparentBackground,
        opaque: bool,
    ) -> Vec<u8> {
        let mut out = vec![0u8; size.0 as usize * size.1 as usize * 4];
        resample_into_band(
            frame,
            source,
            size,
            background,
            opaque,
            BandTarget {
                out: &mut out,
                width: size.0,
                origin_y: 0,
                height: size.1,
                frame: (0, 0, size.0 as i32, size.1 as i32),
                exact: (0.0, 0.0, size.0 as f32, size.1 as f32),
            },
        );
        out
    }

    // Uniform-colour 2x2 frame into a 4x4 band: bilinear of a constant keeps the colour.
    let red = [0u8, 0, 255, 255].repeat(4);
    let scaled = band(
        &red,
        (2, 2),
        (4, 4),
        TransparentBackground::Transparent,
        true,
    );
    assert_eq!(scaled.len(), 4 * 4 * 4);
    assert!(
        scaled
            .as_chunks::<4>()
            .0
            .iter()
            .all(|pixel| pixel == &[0, 0, 255, 255]),
        "the whole band is the media"
    );

    // 2x2 frame of four colours into a 1x1 band: centre sample is the average (a quarter of each).
    let quarters = [
        0u8, 0, 0, 255, // black
        255, 0, 0, 255, // blue
        0, 255, 0, 255, // green
        0, 0, 255, 255, // red
    ];
    assert_eq!(
        band(
            &quarters,
            (2, 2),
            (1, 1),
            TransparentBackground::Transparent,
            true
        ),
        [64, 64, 64, 255]
    );

    // Non-opaque frame over Black: half-alpha white blends to [128, 128, 128, 255] (opaque output).
    let half = [255u8, 255, 255, 128].repeat(4);
    assert_eq!(
        band(&half, (2, 2), (2, 2), TransparentBackground::Black, false),
        [128, 128, 128, 255].repeat(4)
    );

    // Sampler places checkerboard squares by band coordinates (`write_sampled_pixel`), not frame
    // coordinates: square at (0, 0) differs from the one at (16, 0) and is unchanged by the call.
    let squares = band(
        &half,
        (2, 2),
        (32, 32),
        TransparentBackground::Checkerboard,
        false,
    );
    let corner = &squares[..4];
    let sixteen_across = &squares[16 * 4..16 * 4 + 4];
    assert_ne!(corner, sixteen_across, "the next square is another shade");
    assert_eq!(
        corner,
        &squares[..4],
        "and the first square is where it was"
    );
}

/// `compose_media_into_band` with an opaque frame of another size fills only the band's rows and writes alpha 255 everywhere.
///
/// CONTRACT: rows above `origin_y` stay `[0, 0, 0, 0]`; band rows are the media colour (within 4) with alpha 255 taken from the frame itself (`SAMPLE_OPAQUE` writes the raw sample), not from the backdrop road (`pixels_are_opaque`).
#[test]
fn an_opaque_frame_of_another_size_fills_the_band_it_is_drawn_in() {
    let (width, height, band_height, origin_y) = (8u32, 6u32, 4u32, 2u32);
    let surface = DibSurface::create(width, height).expect("a surface to fill");
    let out =
        unsafe { std::slice::from_raw_parts_mut(surface.bits(), (width * height * 4) as usize) };

    let media = [32u8, 64, 128, 255].repeat(4);
    compose_media_into_band(
        &media,
        2,
        2,
        (width, band_height),
        // Never reached: opaque frames take SAMPLE_OPAQUE and ignore the backdrop.
        TransparentBackground::Black,
        true,
        BandTarget {
            out,
            width,
            origin_y,
            height: band_height,
            frame: (0, 0, width as i32, band_height as i32),
            exact: (0.0, 0.0, width as f32, band_height as f32),
        },
    );

    for (row, line) in out.chunks(width as usize * 4).enumerate() {
        for (column, pixel) in line.as_chunks::<4>().0.iter().enumerate() {
            if row < origin_y as usize {
                assert_eq!(
                    pixel,
                    &[0, 0, 0, 0],
                    "row {row} is above the band and is nothing at all"
                );
                continue;
            }

            assert_eq!(pixel[3], 255, "pixel {row}:{column} is opaque");
            for (channel, wanted) in [32i32, 64, 128].iter().enumerate() {
                let got = pixel[channel] as i32;
                assert!(
                    (got - wanted).abs() <= 4,
                    "pixel {row}:{column} is the media: {pixel:?}"
                );
            }
        }
    }
}

/// A frame larger than the band is drawn at its own `frame`/`exact` size, not stretched into the band.
///
/// WHY: past the fit-to-screen cap the window stops growing while the zoomed picture keeps growing, so a repaint gets a frame larger than its band in one or both axes; stretching it into on-screen rows would squash the picture by the panned-off amount, and zoom must not change the picture's shape (`compose_media_into_band`).
#[test]
fn a_frame_bigger_than_its_band_is_drawn_at_the_size_it_is_drawn_at() {
    // Four source rows, only row 3 white. Drawn 32 px tall (8x the 4-row source, 4x the 8-row band)
    // with top -12: band rows 0..7 sample source positions 1.06..1.94 -> rows 1 and 2, both black.
    // Stretching the 4-row source into the band's 8 rows would show row 3 (white) at the bottom.
    let (source_width, source_height) = (2u32, 4u32);
    let mut media = Vec::new();
    for row in 0..source_height {
        let value = if row == source_height - 1 { 255u8 } else { 0 };
        for _ in 0..source_width {
            media.extend_from_slice(&[value, value, value, 255]);
        }
    }

    let (width, height) = (2u32, 8u32);
    let surface = DibSurface::create(width, height).expect("a surface to fill");
    let out =
        unsafe { std::slice::from_raw_parts_mut(surface.bits(), (width * height * 4) as usize) };

    // Band == whole surface: overlay-chrome pins draw media the whole window down
    // (`pinned_band_rows` returns `(0, height)` when `overlay`).
    compose_media_into_band(
        &media,
        source_width,
        source_height,
        (width, height),
        // Never reached: opaque frames take SAMPLE_OPAQUE and ignore the backdrop.
        TransparentBackground::Black,
        true,
        BandTarget {
            out,
            width,
            origin_y: 0,
            height,
            frame: (0, (height as i32 - 32) / 2, source_width as i32, 32),
            exact: (
                0.0,
                ((height as i32 - 32) / 2) as f32,
                source_width as f32,
                32.0,
            ),
        },
    );

    for (row, line) in out.chunks(width as usize * 4).enumerate() {
        for pixel in line.as_chunks::<4>().0 {
            assert!(
                pixel[0] < 16,
                "row {row} of the band is the middle of the picture and not the end of it: {pixel:?}"
            );
        }
    }
}

/// Guard standing both band backdrops (`image_background`, `zoom_background`) for a test and restoring them on drop; house guard pattern (`src/ui/preview_window/tests.rs::PausePreviewSettings`).
///
/// WHY both together: `pinned_band_backdrop` must pick the zoom backdrop for an opaque zoomed picture and the kind's `preview_background` otherwise; moving only one would let the test pass with the branch missing.
struct BandBackdrops {
    image: TransparentBackground,
    zoom: TransparentBackground,
}

impl BandBackdrops {
    fn stood_at(image: TransparentBackground, zoom: TransparentBackground) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = BandBackdrops {
            image: config.image_background,
            zoom: config.zoom_background,
        };
        config.image_background = image;
        config.zoom_background = zoom;

        was
    }
}

impl Drop for BandBackdrops {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.image_background = self.image;
            config.zoom_background = self.zoom;
        }
    }
}

/// `pinned_band_backdrop` uses the zoom backdrop (`zoom_background`, tray `Image -> Pin Mode -> Zoom Background`) only when the picture is zoomed AND opaque; any transparent pixel or unzoomed picture uses `preview_background(kind)` (tray `Background -> Image`, `Transparent` included), whatever the kind.
///
/// CONTRACT: opaque + zoomed -> `zoom_background` (White here); transparent + zoomed -> kind backdrop (Checkerboard here); unzoomed -> kind backdrop; opaque + zoomed `Dds` -> zoom backdrop too.
#[test]
fn a_zoomed_pictures_band_is_the_zooms_backdrop_until_the_picture_has_transparency() {
    let _stood = BandBackdrops::stood_at(
        TransparentBackground::Checkerboard,
        TransparentBackground::White,
    );

    assert_eq!(
        pinned_band_backdrop(MediaType::StaticImage, true, true),
        TransparentBackground::White,
        "an opaque picture the wheel has taken past its window is drawn over the zoom's own backdrop"
    );
    assert_eq!(
        pinned_band_backdrop(MediaType::StaticImage, true, false),
        TransparentBackground::Checkerboard,
        "and a picture with transparency in it over the one its own kind asks for, the width of the band included"
    );
    assert_eq!(
        pinned_band_backdrop(MediaType::StaticImage, false, false),
        TransparentBackground::Checkerboard,
        "which is the backdrop it was drawn over at the size of its window all along"
    );
    assert_eq!(
        pinned_band_backdrop(MediaType::Dds, true, true),
        TransparentBackground::White,
        "and the band is the window's whatever kind of picture the window is standing on"
    );
}

/// `copy_frame_into_band` copies an opaque frame whose source size equals `BandTarget::frame`: a crop of the frame, no resample and no stretch.
///
/// WHY: the deep-zoom pan road. Rejected alternatives: GDI stretch copies the whole frame per move, and the sampler rescales a frame that needs no scaling; the 1:1 copy writes only the band's rows and columns.
#[test]
fn a_frame_drawn_at_its_own_size_is_a_crop_of_it() {
    // Sixteen-row frame at its own size in an 8-row band, top -4: band rows 0..7 are frame rows
    // 4..11 (the middle eight).
    let (width, height) = (4u32, 8u32);
    let mut out = vec![0u8; (width * height * 4) as usize];

    // Each frame row has its own shade (`row * 16`), so a wrong-row crop fails.
    let mut media = Vec::new();
    for row in 0..16u32 {
        for _ in 0..width {
            media.extend_from_slice(&[row as u8 * 16, 0, 0, 255]);
        }
    }

    let drawn = |left: i32, out: &mut [u8]| {
        copy_frame_into_band(
            &media,
            (width, 16),
            true,
            &mut BandTarget {
                out,
                width,
                origin_y: 0,
                height,
                frame: (left, -4, width as i32, 16),
                exact: (left as f32, -4.0, width as f32, 16.0),
            },
        )
    };

    assert!(drawn(0, &mut out), "a frame of its own size is one to copy");
    for row in 0..height as usize {
        let pixel = &out[row * width as usize * 4..row * width as usize * 4 + 4];
        assert_eq!(
            pixel[0],
            (row + 4) as u8 * 16,
            "row {row} of the band is row {} of the picture",
            row + 4
        );
    }

    // Carried 2 px past the left edge: band columns 0..2 get frame columns 2..4; band columns 2..4
    // stay the caller's zeros (backdrop beside a panned picture).
    let mut out = vec![0u8; (width * height * 4) as usize];
    assert!(drawn(-2, &mut out), "a frame carried off the side is one");
    for row in 0..height as usize {
        let line = &out[row * width as usize * 4..(row + 1) * width as usize * 4];
        assert_eq!(
            line.as_chunks::<4>().0[0],
            [(row + 4) as u8 * 16, 0, 0, 255],
            "the columns it still covers are the picture's"
        );
        assert_eq!(
            line.as_chunks::<4>().0[3],
            [0, 0, 0, 0],
            "and the columns it has left are exactly as the caller left them"
        );
    }

    // Source size != frame size: not the copy road (`false`) -> `compose_media_into_band` falls
    // back to `resample_into_band`.
    let mut out = vec![0u8; (width * height * 4) as usize];
    assert!(
        !copy_frame_into_band(
            &media,
            (width, 16),
            true,
            &mut BandTarget {
                out: &mut out,
                width,
                origin_y: 0,
                height,
                frame: (0, -4, width as i32, 8),
                exact: (0.0, -4.0, width as f32, 8.0),
            },
        ),
        "a frame drawn at another size is a scale and not a copy"
    );

    // Non-opaque source (`opaque == false`) never copies, whatever its size: compositing needs the
    // sampler's per-pixel blend.
    let mut out = vec![0u8; (width * height * 4) as usize];
    assert!(
        !copy_frame_into_band(
            &media,
            (width, 16),
            false,
            &mut BandTarget {
                out: &mut out,
                width,
                origin_y: 0,
                height,
                frame: (0, -4, width as i32, 16),
                exact: (0.0, -4.0, width as f32, 16.0),
            },
        ),
        "a frame to be composited is the sampler's"
    );
}

/// `PinFrame::Free` (text/listing pages) resizes one edge at a time: a wider box is a longer line, not a shape to keep, because the layout box is the page.
#[test]
fn a_page_that_is_laid_out_to_its_box_is_resized_one_edge_at_a_time() {
    let window = (0, 0, 400, 300 + pinned_caption_height(96, None));
    let resized = resize_pinned_window(
        window,
        PinResize {
            left: false,
            top: false,
            right: true,
            bottom: false,
        },
        200,
        0,
        96,
        false,
        false,
        PinFrame::Free,
        pinned_caption_height(96, None),
        0,
    );

    let content = content_box_of(
        resized,
        96,
        false,
        false,
        pinned_caption_height(96, None),
        0,
    );
    assert_eq!(content, (0, 30, 600, 330));

    // Floor holds: media height clamps to `PIN_MIN_MEDIA_PIXELS` (48 px at 96 dpi).
    let resized = resize_pinned_window(
        window,
        PinResize {
            left: false,
            top: false,
            right: false,
            bottom: true,
        },
        0,
        -10_000,
        96,
        false,
        false,
        PinFrame::Free,
        pinned_caption_height(96, None),
        0,
    );
    let content = content_box_of(
        resized,
        96,
        false,
        false,
        pinned_caption_height(96, None),
        0,
    );
    assert_eq!(content, (0, 30, 400, 30 + PIN_MIN_MEDIA_PIXELS as i32));
}

/// One pixel `[b, g, r, a]` of a top-down BGRA surface (`window.0` px stride); row/column indexing because painted test windows vary in size.
fn surface_pixel(surface: &[u8], window: (u32, u32), row: usize, column: usize) -> &[u8] {
    let stride = window.0 as usize * 4;
    &surface[row * stride + column * 4..row * stride + column * 4 + 4]
}

#[test]
fn a_picture_the_wheel_has_taken_past_its_window_is_drawn_where_the_zoom_says_it_is() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let (window_width, window_height) = region_size(content);
    // Pan 37.25 px: drawn width 640 centred in a 320 px window -> box starts at -160 + 37 = -123,
    // exact place at -160 + 37.25 = -122.75 (a quarter pixel right of the box).
    let pan = 37.25;
    let (drawn_width, drawn_height) = ((window_width * 2) as u32, (window_height * 2) as u32);

    let mut pin = overlay_pin(
        content,
        PinChrome {
            caption: false,
            bar: false,
            until: None,
        },
    );
    pin.zoom = Some(PinZoom::still(
        (drawn_width as f32, drawn_height as f32),
        (pan, 0.0),
        centred_on(pin.content),
    ));
    stand_pin(Some(pin));

    let hwnd = HWND(0x1000 as *mut _);
    let row = window_height as usize / 2;
    let painted = |media: MediaData| {
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }
        unsafe { render_pinned_preview_at(hwnd, content.0, content.1) };

        let bits =
            ensure_layered_surface(hwnd.0 as isize, window_width as u32, window_height as u32)
                .expect("the surface the paint drew into");
        let surface = unsafe {
            std::slice::from_raw_parts(bits, window_width as usize * window_height as usize * 4)
        };

        (0..window_width as usize)
            .map(|column| {
                surface_pixel(
                    surface,
                    (window_width as u32, window_height as u32),
                    row,
                    column,
                )[0]
            })
            .collect::<Vec<u8>>()
    };

    // `at_the_box`: frame decoded at the box's own size (640x480), each source column a shade
    // `(column % 250) + 1`. The box starts at -123, so window column x maps to source column
    // x + 123 (copy road: source size == frame size).
    let mut at_the_box = Vec::with_capacity((drawn_width * drawn_height * 4) as usize);
    for _ in 0..drawn_height {
        for column in 0..drawn_width {
            at_the_box.extend_from_slice(&[((column % 250) + 1) as u8, 0, 0, 255]);
        }
    }

    let mut media = create_loading_media(drawn_width, drawn_height);
    media.frames[0] = Arc::new(ImageFrame::new(at_the_box, drawn_width, drawn_height, 33));
    media.media_type = MediaType::StaticImage;

    for (column, drawn) in painted(media).into_iter().enumerate() {
        let of_the_picture = ((column as i32 + 123).rem_euclid(250)) as u8 + 1;

        assert_eq!(
            drawn, of_the_picture,
            "column {column} of the window is the picture's own column {of_the_picture}, not {drawn}"
        );
    }

    // Same window from a 1-row striped frame (640x1), not the box size: sampler road.
    // Place starts at -122.75 (box -123), so window column x samples source at x + 122.75: a quarter
    // pixel into the next column -> 191 when black then white, 64 when white then black.
    let stripes: Vec<u8> = (0..drawn_width)
        .flat_map(|column| [(column % 2) as u8 * 255, 0, 0, 255])
        .collect();
    let mut media = create_loading_media(drawn_width, 1);
    media.frames[0] = Arc::new(ImageFrame::new(stripes, drawn_width, 1, 33));
    media.media_type = MediaType::StaticImage;

    for (column, drawn) in painted(media).into_iter().enumerate() {
        let wanted = if column % 2 == 0 { 191 } else { 64 };

        assert!(
            drawn.abs_diff(wanted) <= 1,
            "column {column} of the window is the picture sampled a quarter of a pixel in: {drawn} against {wanted}"
        );
    }

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

#[test]
fn what_a_kind_is_framed_by_follows_what_is_inside_it() {
    // Shaped kinds: pictures, engine-rendered pages, and both video kinds (`Video` is a host the
    // Shell stretches; `NativeVideo` is engine frames scaled into the band).
    // GOTCHA: box changes on video only refit/resize the host or engine; they never restart a player
    // (`relayout_pinned_media`).
    assert_eq!(
        pin_frame(Some(MediaType::StaticImage), false),
        PinFrame::Shaped
    );
    assert_eq!(
        pin_frame(Some(MediaType::AnimatedGif), false),
        PinFrame::Shaped
    );
    assert_eq!(
        pin_frame(Some(MediaType::NativeVideo), false),
        PinFrame::Shaped
    );
    assert_eq!(pin_frame(Some(MediaType::Video), false), PinFrame::Shaped);

    // Free kinds: a text page is poured into any box, and a Full-Mode PDF is the same (Chromium's
    // viewer fits pages to the box, so edges move one at a time) (`pin_frame`).
    assert_eq!(pin_frame(Some(MediaType::Pdf), true), PinFrame::Free);
    assert_eq!(pin_frame(Some(MediaType::Text), false), PinFrame::Free);
    assert_eq!(pin_frame(Some(MediaType::Archive), false), PinFrame::Free);

    // Preview-Mode PDF is Shaped: the pin draws the single hover raster page, so another box shape
    // would stretch it. `pin_frame` branches on `document_is_full` only for `Pdf`; Office, Libre,
    // Calibre, Comic and all other kinds fall to `_ => Shaped` in both modes.
    assert_eq!(pin_frame(Some(MediaType::Pdf), false), PinFrame::Shaped);
    for kind in [
        MediaType::Office,
        MediaType::Libre,
        MediaType::Calibre,
        MediaType::Comic,
    ] {
        assert_eq!(pin_frame(Some(kind), false), PinFrame::Shaped, "{kind:?}");
        assert_eq!(pin_frame(Some(kind), true), PinFrame::Shaped, "{kind:?}");
    }

    // Audio is `PinFrame::None`: a sound card is its own size, never resized or maximized.
    assert_eq!(pin_frame(Some(MediaType::Audio), true), PinFrame::None);
}

#[test]
fn a_video_played_by_ffmpeg_carries_a_transport_bar_that_does_something() {
    // `pin_transport_live` = `!is_played_picture && pin_transport_kind`: true for `Video` (FFmpeg/mpv
    // player: posted keys, seek restarts it) and `NativeVideo` (media engine asked pause/position),
    // false for played pictures and non-bar kinds; feeds `BarShape::interactive`.
    // `pin_transport_kind(Video)` must equal `pin_transport_live(Video)` so no bar draws a button it
    // cannot honour.
    assert_eq!(
        pin_transport_kind(Some(MediaType::Video)),
        pin_transport_live(Some(MediaType::Video)),
        "a bar that cannot be told anything must not draw a button it cannot honour"
    );
    assert!(pin_transport_live(Some(MediaType::NativeVideo)));
    assert!(
        !pin_transport_live(Some(MediaType::Audio)),
        "a sound's controls are the card's, not a bar's"
    );
    assert!(!pin_transport_live(None));
}

#[test]
fn a_maximized_box_is_the_display_by_the_medias_own_shape() {
    let room = ScreenBounds {
        left: 0,
        top: 0,
        right: 1000,
        bottom: 1000,
    };

    // FitToScreen: largest box of the media's own shape inside the room, scaled up or down
    // (`pinned_media_box` -> `scale_dimensions`); no letterbox box of the display's shape.
    assert_eq!(
        pinned_media_box((4000, 3000), room, PreviewScale::FitToScreen),
        (1000, 750)
    );
    assert_eq!(
        pinned_media_box((3000, 4000), room, PreviewScale::FitToScreen),
        (750, 1000)
    );

    // Small media scales up to the room too: FitToScreen means "as large as the display shows it",
    // not "own pixels".
    assert_eq!(
        pinned_media_box((400, 300), room, PreviewScale::FitToScreen),
        (1000, 750)
    );

    // `Percent(100)` (display-change carry, `pin_replaced_box`): keep own pixels when they fit, else
    // fit down proportionally into the room.
    assert_eq!(
        pinned_media_box((400, 300), room, PreviewScale::Percent(100)),
        (400, 300)
    );
    assert_eq!(
        pinned_media_box((4000, 3000), room, PreviewScale::Percent(100)),
        (1000, 750)
    );
}

#[test]
fn a_box_is_centred_in_a_room_and_around_a_point() {
    let room = ScreenBounds {
        left: 100,
        top: 50,
        right: 1100,
        bottom: 850,
    };

    // Smaller box centres in the room; an odd difference leaves a 1 px bias to one side.
    assert_eq!(centred_box((400, 300), room), (400, 300, 800, 600));
    assert_eq!(centred_box((401, 301), room), (399, 299, 800, 600));

    // Oversized box pins to the room's top-left (`(room - size).max(0) / 2`); no middle exists.
    assert_eq!(centred_box((1200, 900), room), (100, 50, 1300, 950));

    // `centred_at` (swap shape): centre point kept, no clamping (callers clamp on display afterwards).
    assert_eq!(centred_at((400, 300), (600, 400)), (400, 250, 800, 550));
    assert_eq!(centred_at((401, 301), (600, 400)), (400, 250, 801, 551));
    assert_eq!(centred_at((400, 300), (-100, 40)), (-300, -110, 100, 190));
}

/// `pin_restore_box` keeps the pre-maximize box while `dragged_from == dragged_to`, and drops it (`None`) on any effective move/resize so the caption shows Maximize again.
#[test]
fn a_restore_puts_back_the_size_the_window_came_from() {
    // Pre-maximize box and the box maximize produced.
    let before = (400, 300, 800, 600);
    let maximized = (100, 100, 1100, 850);

    // Untouched since maximize (`dragged_from == dragged_to`): restore puts `before` back.
    assert_eq!(
        pin_restore_box(Some(before), maximized, maximized),
        Some(before)
    );

    // Moved: restore dropped (`None`) -> caption shows Maximize again.
    assert_eq!(
        pin_restore_box(Some(before), maximized, (150, 400, 1150, 1150)),
        None
    );

    // Resized: same drop, for the same reason; once `restore` is `None`, later movement stays `None`.
    let resized = (100, 100, 700, 550);
    assert_eq!(pin_restore_box(Some(before), maximized, resized), None);
    assert_eq!(pin_restore_box(None, resized, (300, 700, 900, 1150)), None);
}

/// `toggle_pin_maximized` writes `pin.bound` = longest side of the box it chooses (maximize or restore), the ceiling later swaps are fitted into (`pin_swap_room`, `pin_update_box`), like a pulled edge.
///
/// CONTRACT: `PreviewMessage::PinBox` requested on both transitions; bound after maximize is the maximized longest side (an incoming 1280x720 fills it); after restore it is the restored box's longest side, not the maximized ceiling.
#[test]
fn a_maximize_and_its_restore_move_the_bound_with_the_box() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let before = (400, 300, 800, 600);
    stand_pin(Some(overlay_pin(before, PinChrome::always())));

    let mut request = None;
    toggle_pin_maximized(&mut request);
    assert!(
        matches!(request.take(), Some(PreviewMessage::PinBox(_))),
        "a maximize asks for the box it gave the window"
    );

    let (content, bound) = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| (pin.content, pin.bound)))
        .expect("a pin up");
    assert_ne!(content, before, "the window was maximized");
    let maximized = Some((content.2 - content.0).max(content.3 - content.1).max(1));
    assert_eq!(
        bound, maximized,
        "the maximized box is the ceiling a file picked in afterwards is fitted into"
    );

    // 1280x720 into the maximized pin's swap room: FitToScreen fills the bound's square, longer side == bound.
    let (space, dpi) = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| (pin_swap_space(pin), pin.dpi)))
        .expect("a pin up");
    let bounds = work_area_at(space.current.0, space.current.1);
    let swapped = pin_update_box(
        pin_swap_room(space, bounds, dpi),
        (1280, 720),
        PreviewScale::FitToScreen,
    );
    assert_eq!(
        (swapped.2 - swapped.0).max(swapped.3 - swapped.1),
        bound.expect("a maximized pin has a bound"),
        "an engine-drawn file picked in after the maximize fills it"
    );

    toggle_pin_maximized(&mut request);
    assert!(
        matches!(request.take(), Some(PreviewMessage::PinBox(_))),
        "and the restore asks for the box it put aside"
    );
    let (content, bound) = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| (pin.content, pin.bound)))
        .expect("a pin up");
    assert_eq!(
        bound,
        Some((content.2 - content.0).max(content.3 - content.1).max(1)),
        "the restored box is the ceiling again"
    );
    assert_ne!(bound, maximized, "not the maximized ceiling left behind");

    stand_pin(previous_pin);
}

#[test]
fn only_the_kinds_that_play_carry_a_transport_bar() {
    // `pin_transport_kind`: Video and NativeVideo true (playhead to show); Audio, StaticImage and None
    // false (a sound card carries its own bar, drawn by the audio page). Played pictures are true too
    // (`is_played_picture`, not asserted here).
    assert!(pin_transport_kind(Some(MediaType::Video)));
    assert!(pin_transport_kind(Some(MediaType::NativeVideo)));
    assert!(!pin_transport_kind(Some(MediaType::Audio)));
    assert!(!pin_transport_kind(Some(MediaType::StaticImage)));
    assert!(!pin_transport_kind(None));
}

/// `pin_media_is_alive` must copy `media_type` out and drop the `CURRENT_MEDIA` lock before asking `is_video_process_running` (which re-locks it); holding it deadlocks.
///
/// Test: a video with no player answers false from another thread within 5 s; `navigating == true` answers true immediately.
#[test]
fn asking_after_a_pinned_players_liveness_does_not_stall_on_the_media_it_asks_about() {
    let _room = the_room_to_itself();

    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut video = create_loading_media(8, 8);
    video.media_type = MediaType::Video;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let (sender, receiver) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        let _ = sender.send(pin_media_is_alive(false));
    });

    let answer = receiver.recv_timeout(Duration::from_secs(5)).expect(
        "the ask came back: a player is reached *through* the media, so the media must not \
             still be held when it is asked about",
    );
    assert!(!answer, "a video with no player behind it is not alive");

    // `navigating == true` (a file is on its way, `a_file_is_on_its_way` in `event_loop.rs`)
    // short-circuits `pin_media_is_alive` to true: a refused swap empties the media slot, and a pin
    // heading to another file is not a window onto nothing.
    assert!(
        pin_media_is_alive(true),
        "a pin already being shown another file is not a pin that came apart"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
}

/// A `NativeVideo` pin whose engine session failed is alive while a next file is already pending: it is stepped over, not closed.
///
/// WHY: the swap empties `CURRENT_MEDIA` before it knows whether the engine takes the incoming file; reading the gone player as `MediaGone` closed the pin a tick before the queued walk step could install (`pin_media_is_alive`).
#[test]
fn a_pinned_film_the_engine_failed_at_is_stepped_over_rather_than_closed() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut film = create_loading_media(8, 8);
    film.media_type = MediaType::NativeVideo;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(film);
    }

    let mut pin = overlay_pin((0, 0, 80, 60), PinChrome::always());
    pin.path = PathBuf::from("C:\\folder\\broken.mp4");
    stand_pin(Some(pin));

    // Mirrors `a_file_is_on_its_way` (`event_loop.rs`), the `navigating` argument to
    // `pin_command_request` -> `pin_media_is_alive`; that OR also includes `pin_walk_wait` and
    // `pin_swap_hold`, not modelled here. The queued walk is what the failing tick leaves behind.
    let walk: Option<PinStep> = Some(PinStep {
        at: PathBuf::from("C:\\folder\\next.mp4"),
        from: PathBuf::from("C:\\folder\\broken.mp4"),
        direction: 1,
        to_the_end: None,
        order: vec![
            PathBuf::from("C:\\folder\\broken.mp4"),
            PathBuf::from("C:\\folder\\next.mp4"),
        ],
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: None,
    });
    let load: Option<PinLoad> = None;
    let awaiting_box: Option<PathBuf> = None;
    let held_pick: Option<PathBuf> = None;

    assert!(
        !pin_media_is_alive(false),
        "a film the engine is failing at, with nothing queued to replace it, is still a pin \
             that has come apart: this is the close that stays"
    );
    assert!(
        pin_media_is_alive(
            walk.is_some() || load.is_some() || awaiting_box.is_some() || held_pick.is_some()
        ),
        "and the same film with the walk queued is not a pin that came apart: the player is \
             gone because the pin is on its way to being shown something else, so the walk gets \
             to be taken up rather than the window coming down under it"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// An engine page pin whose browser is still starting is alive: `webview_preview::is_behind` is true while the path is owed (`publish_want_for_test`), false once nothing is owed and no window shows (`clear_want_for_test`) -> `pin_media_is_alive` false.
#[test]
fn an_engine_coming_up_for_a_pinned_document_is_not_a_pin_that_came_apart() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-engine");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("drawing.svg");
    std::fs::write(
        &path,
        br#"<svg xmlns="http://www.w3.org/2000/svg" width="40" height="24"/>"#,
    )
    .expect("a written file");

    let mut media = create_loading_media(8, 8);
    media.media_type = MediaType::EngineSvg;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    let mut pin = overlay_pin((0, 0, 80, 60), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // Browser coming up: the want is published for this path, no engine window exists yet.
    webview_preview::publish_want_for_test(&path);
    assert!(
        pin_media_is_alive(false),
        "a browser that is coming up is the thing the pin is a window onto"
    );

    // Nothing owed and nothing showing: the pin comes down.
    webview_preview::clear_want_for_test();
    assert!(
        !pin_media_is_alive(false),
        "a document the engine no longer owes and no window shows is a window onto nothing"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    let _ = std::fs::remove_dir_all(&folder);
}

/// A collapsed pin's parked player (`BubblePause::Player`) is not "come apart": `pin_media_is_alive` is true while `bubble_pause` is `Some` and also while `pin_is_collapsed()` alone; restoring the window (`collapsed = false`) makes a gone Video player answer false.
#[test]
fn a_player_the_bubble_parked_is_not_a_pin_that_came_apart() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut video = create_loading_media(8, 8);
    video.media_type = MediaType::Video;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(video);
    }

    let mut pin = overlay_pin((0, 0, 80, 60), PinChrome::always());
    pin.collapsed = true;
    pin.bubble_pause = Some(BubblePause::Player(12.5));
    stand_pin(Some(pin));

    assert!(
        pin_media_is_alive(false),
        "the player is parked rather than gone: the pin is a bubble standing for it"
    );

    // Park cleared: still alive because `pin_is_collapsed()` alone short-circuits to true (the bubble
    // shows an app-held frame, not a player window; see
    // `a_film_behind_a_bubble_that_has_gone_leaves_the_bubble_standing`).
    update_pin_bubble_pause(None);
    assert!(
        pin_media_is_alive(false),
        "a video whose player is simply gone is still a picture in the circle, so the bubble stands"
    );

    // Restored window: the same Video kind now fails the kind arm (`is_video_process_running`
    // false), because a window's band is a hole for the player's window.
    let mut up = take_pin_for_a_test().expect("the pin is up");
    up.collapsed = false;
    stand_pin(Some(up));
    assert!(
        !pin_media_is_alive(false),
        "a video whose player is gone is a window onto nothing"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A `NativeVideo` pin collapsed into its bubble stays alive with its player gone: `pin_is_collapsed()` exempts it from the kind arm; restored (`collapsed = false`), the same missing player answers false.
///
/// WHY: a walk step onto a file whose player never came up (engine refused, swap killed the old player) leaves no player and nothing yet installed; a liveness read that closed the pin over it killed the bubble for a press that only asked for the next file (`pin_media_is_alive`). The exemption is the bubble's, not the pin's.
#[test]
fn a_film_behind_a_bubble_that_has_gone_leaves_the_bubble_standing() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut film = create_loading_media(8, 8);
    film.media_type = MediaType::NativeVideo;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(film);
    }

    let mut pin = overlay_pin((0, 0, 80, 60), PinChrome::always());
    pin.path = PathBuf::from("C:\\folder\\a-film-the-engine-refused.mp4");
    pin.collapsed = true;
    stand_pin(Some(pin));

    assert!(
        pin_media_is_alive(false),
        "a film behind a bubble with no player running is not a pin that came apart: the circle \
         shows the frame it has, and a bubble that vanished would take with it the only way back to \
         the file it was showing"
    );

    // Un-collapsed: the same film is a window onto nothing again; the exemption only covered the
    // hidden band behind the bubble.
    let mut up = take_pin_for_a_test().expect("the pin is up");
    up.collapsed = false;
    stand_pin(Some(up));
    assert!(
        !pin_media_is_alive(false),
        "a film whose player is gone is still a window onto nothing where the window is what is on \
         screen"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// `take_the_pinned_media_down_for_a_swap` leaves `CURRENT_MEDIA` alone while the pin is collapsed (the bubble draws its face from that very media); on a windowed pin it clears the slot (`take_down_pinned_media`).
///
/// WHY: a bubble has no band to fill with the incoming file; wiping the media on a step that cannot be shown would replace the film's face with the theme face until another is installed.
#[test]
fn a_bubble_keeps_the_film_it_is_showing_when_a_swap_takes_the_standing_one_down() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut film = create_loading_media(8, 8);
    film.media_type = MediaType::NativeVideo;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(film);
    }

    let mut pin = overlay_pin((0, 0, 80, 60), PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));

    // The step's source/target paths: `take_down_pinned_media` keeps the PDF viewer open only in
    // Full Mode and only when both resolve as PDFs (`viewer_pdf_for`).
    let (showing, coming) = (PathBuf::from("a.png"), PathBuf::from("b.png"));

    take_the_pinned_media_down_for_a_swap(&showing, &coming);
    assert!(
        CURRENT_MEDIA
            .lock()
            .ok()
            .is_some_and(|media| media.is_some()),
        "the media a bubble is drawing its picture out of is not taken off the bubble by a swap \
         that has not happened yet"
    );

    // Windowed pin: the take-down runs and `CURRENT_MEDIA` becomes `None` (the band belongs to the
    // incoming player's window).
    let mut up = take_pin_for_a_test().expect("the pin is up");
    up.collapsed = false;
    stand_pin(Some(up));

    take_the_pinned_media_down_for_a_swap(&showing, &coming);
    assert!(
        CURRENT_MEDIA
            .lock()
            .ok()
            .is_some_and(|media| media.is_none()),
        "a window is a hole for the incoming player's own window, so the outgoing frame goes with \
         the file it was of"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// An `Audio` pin is always alive in `pin_media_is_alive` (the card is app-drawn text; the player is between passes), so a looping sound is not closed at the end of each pass.
#[test]
fn a_pinned_sound_is_not_a_pin_that_came_apart_between_passes() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-sound");
    let path = folder.join("pass.mp3");
    std::fs::create_dir_all(&folder).expect("a test folder");
    std::fs::write(&path, b"not really a sound").expect("a written file");

    let mut sound = create_loading_media(8, 8);
    sound.media_type = MediaType::Audio;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(sound);
    }

    let mut pin = overlay_pin((0, 0, 80, 60), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    assert!(
        pin_media_is_alive(false),
        "a card is this app's own text: a player between two passes is not a window onto \
             nothing, and taking the window down for it closed a looping sound at the end of \
             every pass"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    let _ = std::fs::remove_dir_all(&folder);
}

#[test]
fn every_film_has_a_band_the_pin_wins_the_point_of() {
    assert!(
        film_band_is_hit_testable(MediaType::Video),
        "a film is a picture the pin is carried by whichever player draws it — mpv's or          FFmpeg's — so a press on it is the pin's and not the player's window's"
    );

    for (kind, what) in [
        (
            MediaType::NativeVideo,
            "a video the media engine draws into this app's own band",
        ),
        (
            MediaType::StaticImage,
            "a picture, whose band is this window's pixels already",
        ),
        (
            MediaType::EngineSvg,
            "a document the browser engine draws in a window of its own",
        ),
        (
            MediaType::EngineFont,
            "a specimen the browser engine draws the same way",
        ),
    ] {
        assert!(
            !film_band_is_hit_testable(kind),
            "{what} is left exactly as it was, whatever player was last begun"
        );
    }
}

/// `a_pages_band_is_hit_testable` = `media.is_engine() && !runs`: a pin-carried engine page (`EngineSvg`/`EngineFont`, not running) gets the alpha-1 band claim (press is the pin's; picture is the Shell thumbnail), a running page keeps alpha 0 so links/selection/wheel reach it.
#[test]
fn a_pages_band_is_the_pins_point_to_win_unless_the_page_runs() {
    for kind in [MediaType::EngineSvg, MediaType::EngineFont] {
        assert!(
            a_pages_band_is_hit_testable(kind, false),
            "{kind:?} is a document or a specimen: a press on it is the pin's, and the picture in the band              is the Shell's thumbnail of the page"
        );
        assert!(
            !a_pages_band_is_hit_testable(kind, true),
            "{kind:?} can also be a page of HTML, which runs: its band is the page's to click"
        );
    }

    for kind in [
        MediaType::StaticImage,
        MediaType::Text,
        MediaType::NativeVideo,
        MediaType::Video,
    ] {
        assert!(
            !a_pages_band_is_hit_testable(kind, false),
            "{kind:?} has no page of the engine's in its band"
        );
    }
}

/// `fill_band_hit_testable` writes `[1, 1, 1, 1]` over rows `origin_y..origin_y + height` and nowhere else; `blend_pixel_over` of that pixel over any backdrop 0..=255 shifts each channel by at most 1 (rounds down by 1 from backdrop 129 up).
///
/// CONTRACT: rows outside the band stay caller's zeros; alpha 1/255 is visible at most one step of 255 and still hit-tests as the pin's.
#[test]
fn a_band_the_pin_wins_is_one_part_in_255_and_only_over_the_band() {
    let (width, height) = (8u32, 8u32);
    let (origin_y, band_height) = (2u32, 3u32);
    let mut out = vec![0u8; (width * height * 4) as usize];

    fill_band_hit_testable(&mut out, width, origin_y, band_height);

    for row in 0..height as usize {
        let in_band = row >= origin_y as usize && row < (origin_y + band_height) as usize;
        for column in 0..width as usize {
            assert_eq!(
                surface_pixel(&out, (width, height), row, column),
                if in_band {
                    &[1, 1, 1, 1]
                } else {
                    &[0, 0, 0, 0]
                },
                "row {row} column {column}: the band is the least a pixel can be, and every row \
                 outside it is left exactly as the window painted it"
            );
        }
    }

    for backdrop in 0u32..=255 {
        let mut pixel = [backdrop as u8, backdrop as u8, backdrop as u8, 255];
        blend_pixel_over(&[1, 1, 1, 1], &mut pixel, backdrop, backdrop, backdrop);
        assert!(
            (pixel[0] as i32 - backdrop as i32).abs() <= 1,
            "one part in 255 over a backdrop of {backdrop} leaves {}, which is more than the one \
             step of 255 nothing can see",
            pixel[0]
        );
    }
}

/// `centred_pin_box` moves a pin to the middle of its display room without changing size: it centres the full window box (bands included) then maps back to the media box through `content_box_of`; an overlay pin's window equals its media, so a screen-fitted one is already centred.
#[test]
fn a_double_click_puts_a_pin_in_the_middle_of_its_screen() {
    let room = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1040,
    };

    // Overlay pin (window == media): a box already the room's full height and centred is returned
    // unchanged -> no vertical gap opened.
    let fitted = (135, 0, 1785, 1040);
    assert_eq!(
        centred_pin_box(fitted, 96, false, true, 0, 0, room),
        fitted,
        "a window fitted to the screen was moved off the middle of it, or given a gap above it or \
         below"
    );

    // 400x300 at (0, 0) in 1920x1040 -> left (1920-400)/2 = 760, top (1040-300)/2 = 370.
    assert_eq!(
        centred_pin_box((0, 0, 400, 300), 96, false, true, 0, 0, room),
        (760, 370, 1160, 670),
        "a window smaller than the screen was not put in the middle of it"
    );

    // Banded pin (transport bar on): the window (400 x 300+bands) is centred in the room, so the
    // media box below the caption comes out offset; `pinned_window_box_of` reconstructs it.
    let bands = 30 + pinned_transport_height(96, true);
    let banded_window = (0, 0, 400, 300 + bands);
    let banded = centred_pin_box(banded_window, 96, true, false, 30, 0, room);
    let window = pinned_window_box_of(banded, 96, true, false, 30);

    assert_eq!(
        (window.2 - window.0, window.3 - window.1),
        (400, 300 + bands),
        "centring changed the size of a window whose chrome is in bands"
    );
    assert_eq!(
        window.1,
        (room.bottom - room.top - (300 + bands)) / 2,
        "the box put in the middle is the window's own, bands and all, rather than the media's"
    );
}

/// `fill_band_backdrop` fills only the band outside `frame` (rows above/below, columns left/right), leaving the picture box untouched for the compose that follows (`compose_media_into_band`).
///
/// WHY: the picture's pixels are overwritten next; filling them first cost 2.0 ms of a 144 Hz frame's 6.94 ms on a 3440x1440 band. Sentinel `[7, 7, 7, 7]` proves exactly which pixels were touched.
#[test]
fn a_backdrops_fill_leaves_the_box_the_picture_lands_on_alone() {
    let (width, height) = (24u32, 8u32);
    let surface = DibSurface::create(width, height).expect("a band to fill");
    let out =
        unsafe { std::slice::from_raw_parts_mut(surface.bits(), (width * height * 4) as usize) };

    let sentinel = [7u8, 7, 7, 7];
    for pixel in out.as_chunks_mut::<4>().0.iter_mut() {
        *pixel = sentinel;
    }

    // Picture box rows 2..5, columns 8..15 of the 24x8 band (`frame` is left, top, width, height).
    fill_band_backdrop(
        out,
        width,
        0,
        height,
        (8, 2, 8, 4),
        TransparentBackground::White,
    );

    let at = |x: u32, y: u32| {
        let start = (y * width + x) as usize * 4;
        [out[start], out[start + 1], out[start + 2], out[start + 3]]
    };
    let backdrop = [255u8, 255, 255, 255];

    assert_eq!(
        at(8, 0),
        backdrop,
        "the rows above the picture are the backdrop"
    );
    assert_eq!(
        at(0, 3),
        backdrop,
        "and the columns before it on a row it lands on"
    );
    assert_eq!(at(23, 3), backdrop, "and the columns after it");
    assert_eq!(at(8, 7), backdrop, "and the rows below it");

    assert_eq!(
        at(8, 2),
        sentinel,
        "the picture's own box is left exactly as it was"
    );
    assert_eq!(at(15, 5), sentinel, "to its last row and column");
    assert_eq!(
        at(7, 3),
        backdrop,
        "and the column it starts at is the first of the backdrop"
    );
    assert_eq!(
        at(16, 3),
        backdrop,
        "as the one it stops at is the first of the backdrop after it"
    );
}

/// `fill_band_backdrop` with `Transparent` leaves pixels of any coverage untouched (the caller's surface is already the see-through band); alpha-0 pixels get the `[1, 1, 1, 1]` hit-test claim (`claim_the_holes`).
#[test]
fn a_transparent_backdrop_is_left_as_the_band_already_was() {
    let (width, height) = (8u32, 4u32);
    let surface = DibSurface::create(width, height).expect("a band to fill");
    let out =
        unsafe { std::slice::from_raw_parts_mut(surface.bits(), (width * height * 4) as usize) };

    let sentinel = [7u8, 7, 7, 7];
    for pixel in out.as_chunks_mut::<4>().0.iter_mut() {
        *pixel = sentinel;
    }

    // Centred picture box in the 8x4 band (columns 2..4, rows 1..2); sentinel alpha 7 is non-empty,
    // so Transparent must not touch it.
    fill_band_backdrop(
        out,
        width,
        0,
        height,
        (2, 1, 4, 2),
        TransparentBackground::Transparent,
    );

    assert!(
        out.as_chunks::<4>()
            .0
            .iter()
            .all(|pixel| *pixel == sentinel),
        "a transparent backdrop wrote over pixels the caller had already placed"
    );
}

/// Checkerboard squares are indexed by the pixel's band column (`fill_backdrop_span` -> `first_column + column`), not by its offset in the filled run: the strip after a picture continues the band's squares instead of restarting them at its edge.
#[test]
fn a_checkerboard_backdrop_keeps_its_squares_wherever_the_picture_leaves_it() {
    let (width, height) = (48u32, 4u32);
    let surface = DibSurface::create(width, height).expect("a band to fill");
    let out =
        unsafe { std::slice::from_raw_parts_mut(surface.bits(), (width * height * 4) as usize) };
    out.fill(0);

    // Picture covers the band's first 16 columns; the filled strip starts at column 16 (square 1 of
    // 16 px squares).
    fill_band_backdrop(
        out,
        width,
        0,
        height,
        (0, 0, 16, height as i32),
        TransparentBackground::Checkerboard,
    );

    let at = |x: u32, y: u32| {
        let start = (y * width + x) as usize * 4;
        [out[start], out[start + 1], out[start + 2], out[start + 3]]
    };

    // 16 px squares, `checkerboard_color`: (x/16 + y/16) even -> light 224, odd -> dark 144. Row 0 has
    // light at columns 0..15, dark at 16..31, light at 32..47.
    assert_eq!(
        at(16, 0),
        [144, 144, 144, 255],
        "the strip begins on the band's own second square"
    );
    assert_eq!(
        at(31, 0),
        [144, 144, 144, 255],
        "which runs to the end of its sixteen"
    );
    assert_eq!(
        at(32, 0),
        [224, 224, 224, 255],
        "and the square after it is the other colour"
    );
    assert_eq!(
        at(0, 0),
        [0, 0, 0, 0],
        "the picture's own columns were left as the caller left them"
    );
}

/// A narrow banded page (`overlay == false`, `hides_chrome == false`) still owns its caption rows: `render_pinned_preview_at` paints the `[1, 1, 1, 1]` hit-test claim on `chrome_rows_are_hit_testable` rows while the media fills only `pinned_band_rows`, and the strips still get their `CHROME_SURFACE` caption.
///
/// WHY: a caption is drawn at any width > 0 (`caption_fits`; narrow drops name, pill, then buttons from the left via `button_boxes`). Without the claim, rows the surface left empty are a hole across the top of a layered window and presses fall through to the desktop. Overlay pictures instead draw media across the caption rows (band == window).
#[test]
fn a_page_too_narrow_for_all_of_its_caption_is_still_a_whole_window() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    // Uniform page colour so every painted row reports whether it is the claim or the page.
    let page = [200u8, 200, 200, 255];

    // 120 px wide -> `button_boxes` keeps fewer than all caption buttons (Close/Maximize only; the
    // walk buttons are dropped).
    let content = (100, 80, 220, 300);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.dpi = 96;
    pin.frame = PinFrame::Free;
    pin.overlay = false;
    pin.zoom = None;
    let caption = pin.caption;
    stand_pin(Some(pin));

    let (width, height) = the_pins_window_size();
    assert!(
        caption > 0 && pin_chrome::caption_fits(width, 96, true),
        "a caption is drawn at any width the window has"
    );
    assert!(
        pin_chrome::button_boxes(width, caption, 96, true, false).len() < 8,
        "and this page is narrow enough that it has given up buttons: {width} wide"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(static_image_media(
            Arc::new(ImageFrame::new(page.repeat(120 * 220), 120, 220, 0)),
            MediaType::Text,
        ));
    }
    let hwnd = HWND(0x1000 as *mut _);
    unsafe { render_pinned_preview_at(hwnd, content.0, content.1) };

    let painted = the_painted_surface(hwnd, width, height);
    for row in 0..caption as usize {
        for column in 0..width as usize {
            assert_eq!(
                surface_pixel(&painted, (width as u32, height as u32), row, column),
                &[1, 1, 1, 1],
                "row {row} column {column} is the pin's own claim, rather than a hole across the top \
                 of the window"
            );
        }
    }
    assert_eq!(
        surface_pixel(&painted, (width as u32, height as u32), caption as usize, 0),
        page,
        "while the media's own rows under the bar are the page's, not the bar's"
    );

    // Caption strip surface was painted at window width x caption height even though the pin's
    // bitmap holds only the claim there (strips draw from `CHROME_SURFACE`).
    CHROME_SURFACE.with(|cell| {
        assert_eq!(
            cell.borrow()
                .as_ref()
                .map(|surface| (surface.width, surface.height)),
            Some((width as u32, caption as u32)),
            "a page this narrow still has its caption painted, for the strips"
        );
    });

    // Same page as an overlay StaticImage: band == window, so the picture's own pixels occupy rows
    // 0..caption too; the caption strip is painted only into `CHROME_SURFACE`, never the bitmap.
    with_pin(|pin| {
        pin.frame = PinFrame::Shaped;
        pin.overlay = true;
    });
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(static_image_media(
            Arc::new(ImageFrame::new(page.repeat(120 * 220), 120, 220, 0)),
            MediaType::StaticImage,
        ));
    }
    let (width, height) = the_pins_window_size();
    unsafe { render_pinned_preview_at(hwnd, content.0, content.1) };
    let painted = the_painted_surface(hwnd, width, height);
    assert_eq!(
        surface_pixel(&painted, (width as u32, height as u32), 0, 0),
        page,
        "a picture's own pixels stand in the rows the caption's band would have taken"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// `PinnedPreview::window_size` of the standing pin (panics if none): `(width, height)` in physical px, media box plus any chrome bands and playlist.
fn the_pins_window_size() -> (i32, i32) {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_size()))
        .expect("a pin up")
}

/// Copy of the layered surface `render_pinned_preview_at` painted (`ensure_layered_surface` bits, BGRA top-down, `width * height * 4` bytes).
fn the_painted_surface(hwnd: HWND, width: i32, height: i32) -> Vec<u8> {
    let bits = ensure_layered_surface(hwnd.0 as isize, width as u32, height as u32)
        .expect("the surface the paint wrote");
    unsafe { std::slice::from_raw_parts(bits, width as usize * height as usize * 4) }.to_vec()
}

/// Resize paints alternate the picture between surface row 0 and 1 (one row of slack) and move the window up by the same row (`the_slack_a_resize_paints_with`): the picture lands on the pin's box (y, y + height) on every paint while the window changes y by 1 px per paint.
///
/// WHY: a window that only changes size leaves a frozen strip on the desktop (shrink ghost); moving one pixel makes the desktop redraw it. Rejected: moving the window without slack (picture visibly a pixel off and shivers). Non-resize paint asks `(0, 0)`.
#[test]
fn a_resize_paints_a_row_of_slack_so_the_window_moves_and_the_picture_does_not() {
    // Window standing at (x, y) = (100, 100), 600 px tall; `the_slack_a_resize_paints_with` is
    // called once per paint of the drag.
    let (x, y, height) = (100, 100, 600);

    let mut places = Vec::new();
    let mut landed = Vec::new();
    for _ in 0..6 {
        let (padding, slack) = paint::the_slack_a_resize_paints_with(true);
        assert_eq!(
            slack, 1,
            "a resize's surface is one row taller than the pin"
        );

        let place = (x, y - padding);
        places.push(place);
        // Picture's on-screen top/bottom = window place + the padding row the paint put the picture down by.
        landed.push((place.1 + padding, place.1 + padding + height));
    }

    for (top, bottom) in &landed {
        assert_eq!(
            (*top, *bottom),
            (y, y + height),
            "the picture was not on the box the pointer asked for"
        );
    }
    for pair in places.windows(2) {
        assert_ne!(
            pair[0], pair[1],
            "the window stood still from one paint to the next, which leaves the strip it gave up"
        );
        assert_eq!(
            (pair[0].1 - pair[1].1).abs(),
            1,
            "the window moved by more than the row of slack it carries"
        );
    }

    // Non-resize paint has no slack and resets the stored row to 0 (asserted twice: with the
    // message and bare).
    assert_eq!(
        paint::the_slack_a_resize_paints_with(false),
        (0, 0),
        "a paint that is not a resize asks the surface for nothing"
    );
    assert_eq!(paint::the_slack_a_resize_paints_with(false), (0, 0));
}

/// `the_row_a_resize_paints_the_picture_down` returns the padding row the last resize paint chose (`place_the_chrome_strips` adds it to child client y so strips ride the window's upward move with the picture), and returns 0 unless a `PinDragAction::Resize` drag is in flight.
///
/// CONTRACT: no drag -> 0 even after a resize paint; during a resize drag it matches `the_slack_a_resize_paints_with(true).0`; `dragging = None` -> 0 (a release that never repaints cannot leave children shifted).
#[test]
fn the_children_are_put_back_down_by_the_row_a_resize_paints_the_picture_down() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.caption = 30;
    pin.overlay = false;
    stand_pin(Some(pin));

    // No resize drag in flight -> 0, regardless of the stored row a previous resize paint left.
    assert_eq!(paint::the_row_a_resize_paints_the_picture_down(), 0);

    with_pin(|pin| {
        pin.dragging = Some(PinDrag {
            from: (0, 0),
            window: content,
            action: PinDragAction::Resize(edge(false, false, true, false)),
            delivered: true,
            carried: (i32::MIN, i32::MIN),
        });
    });

    // During a resize drag the answer equals the padding the paint just chose;
    // `place_the_chrome_strips` adds that row to the strips' client y so they stay on the box the
    // picture landed on (`the_slack_a_resize_paints_with`).
    for _ in 0..4 {
        let (padding, slack) = paint::the_slack_a_resize_paints_with(true);
        assert_eq!(
            slack, 1,
            "a resize's surface is one row taller than the pin"
        );
        assert_eq!(
            paint::the_row_a_resize_paints_the_picture_down(),
            padding,
            "the children are owed the row this paint just chose"
        );
    }

    // Drag cleared without repaint: answer 0, so the stored row is not applied to stopped children.
    with_pin(|pin| pin.dragging = None);
    assert_eq!(paint::the_row_a_resize_paints_the_picture_down(), 0);

    stand_pin(previous_pin);
}

/// `take_up_pinned_window_with_facts` carries the standing pin's `PinChrome` (with `until: None`) only when the new kind's `overlay` and `hides_chrome` match; otherwise `PinChrome::hidden()` for hides-chrome kinds or `PinChrome::always()` for band kinds. First pin -> hidden.
///
/// CONTRACT: `until` (test-only arrival window) never survives a take-up; a step within one chrome mode keeps pointer-shown strips; a step across modes drops them; `refresh_pin_chrome` asks strips back from the pointer afterwards.
#[test]
fn every_spawn_hides_the_pins_chrome_and_a_step_carries_the_pointers() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let stand_media = |kind| {
        let mut media = create_loading_media(320, 240);
        media.media_type = kind;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }
    };

    // First pin (no standing pin): StaticImage overlay kind -> PinChrome::hidden(), until None.
    stand_media(MediaType::StaticImage);
    let arrived = take_up_pinned_window(&PathBuf::from("first-picture.png"), (100, 80, 420, 320));
    assert!(
        !arrived.chrome.caption && !arrived.chrome.bar && arrived.chrome.until.is_none(),
        "a first pin comes up hidden: caption {}, bar {}, arrival {:?}",
        arrived.chrome.caption,
        arrived.chrome.bar,
        arrived.chrome.until
    );

    // Re-pin with the same file and chrome mode: carried chrome is the standing pin's (here hidden),
    // and `until` is cleared.
    stand_pin(Some(arrived));
    stand_media(MediaType::StaticImage);
    let again = take_up_pinned_window(&PathBuf::from("first-picture.png"), (100, 80, 420, 320));
    assert!(
        !again.chrome.caption && !again.chrome.bar && again.chrome.until.is_none(),
        "pinning the file again comes up hidden: caption {}, bar {}, arrival {:?}",
        again.chrome.caption,
        again.chrome.bar,
        again.chrome.until
    );

    // Step to another StaticImage (same chrome mode): carries the standing hidden chrome; a pointer
    // resting on a caption would carry caption=true instead.
    stand_pin(Some(again));
    stand_media(MediaType::StaticImage);
    let mut stepped =
        take_up_pinned_window(&PathBuf::from("second-picture.png"), (100, 80, 420, 320));
    assert!(
        !stepped.chrome.caption && !stepped.chrome.bar,
        "a step carries the chrome the pointer left, which here is none"
    );

    // Pointer near the window box (`window.0 + 5, window.1`): `refresh_pin_chrome` shows the caption
    // strip (returns changed=true); away from it hides it again.
    let window = stepped.window_box();
    let after_arrival = Instant::now() + Duration::from_secs(2);
    let changed = refresh_pin_chrome(&mut stepped, after_arrival, Some((window.0 + 5, window.1)));
    assert!(
        changed && stepped.chrome.caption,
        "a hover after the step shows the caption again"
    );
    refresh_pin_chrome(&mut stepped, after_arrival, Some((-1000, -1000)));
    assert!(
        !stepped.chrome.caption,
        "while away from the window the stepped-on chrome stays hidden"
    );

    // Standing pin caption=true + test-only `until`: the step carries caption=true, bar=false,
    // until=None (an arrival belongs to the file the window arrived on).
    stand_pin(Some(stepped));
    with_pin(|pin| {
        pin.chrome.caption = true;
        pin.chrome.until = Some(Instant::now() + Duration::from_secs(5));
    });
    stand_media(MediaType::StaticImage);
    let carried = take_up_pinned_window(&PathBuf::from("third-picture.png"), (100, 80, 420, 320));
    assert!(
        carried.chrome.caption && !carried.chrome.bar && carried.chrome.until.is_none(),
        "the caption the pointer asked for stays up over the file that replaced the picture:          caption {}, bar {}, arrival {:?}",
        carried.chrome.caption,
        carried.chrome.bar,
        carried.chrome.until
    );

    // Cross-mode step: StaticImage -> Text (band kind) gets `always()` (`hides_chrome` false); then
    // Text -> Video (overlay) gets `hidden()`: no carry across a mode change.
    stand_pin(Some(carried));
    stand_media(MediaType::Text);
    let bands = take_up_pinned_window(&PathBuf::from("note.txt"), (100, 80, 420, 320));
    assert!(
        !bands.hides_chrome,
        "a text pin keeps its chrome in bands, which is the carry a step onto it leaves alone"
    );
    stand_pin(Some(bands));
    stand_media(MediaType::Video);
    let crossed = take_up_pinned_window(&PathBuf::from("film.mkv"), (100, 80, 420, 320));
    assert!(
        !crossed.chrome.caption && !crossed.chrome.bar && crossed.chrome.until.is_none(),
        "a step onto a film hides the chrome rather than re-arming the arrival"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A Full-Mode PDF (`document_is_full == true`) has `PinFrame::Free` and `overlay == false`: chrome in strips around Chromium's viewer, which sits in `the_documents_area` (inset by `PIN_DOCUMENT_MARGIN_PIXELS` on every side).
///
/// WHY: the band is Chromium's live window; a layered window's pixels cannot appear above it, so a caption painted over the band would sit under the document. The margin is the pin's painted frame, at least `PIN_RESIZE_BORDER_PIXELS` deep on the left/right/bottom so presses there resize (`pin_resize_edge`); the caption above is the drag area. Preview-Mode PDF is the opposite: `Shaped` with overlay chrome, caption pointer-shown.
#[test]
fn a_pinned_document_keeps_its_chrome_in_strips_and_its_viewer_inset() {
    // Full Mode: pin_frame Free, overlay false, hides_chrome false (caption always shows), chrome rows claim the press.
    let overlay = pin_overlay_chrome(Some(MediaType::Pdf), false, true);

    assert!(
        !overlay,
        "a document's chrome is in bands around its viewer rather than over it"
    );
    assert_eq!(pin_frame(Some(MediaType::Pdf), true), PinFrame::Free);
    assert!(
        !pin_hides_chrome(Some(MediaType::Pdf), false, true),
        "so the caption never comes and goes: it is the window's title bar, its buttons and all"
    );
    assert!(
        chrome_rows_are_hit_testable(overlay),
        "and its rows are the pin's claim, which is what a press on the caption and its buttons \
         is answered by"
    );

    // Preview Mode: pin_frame Shaped, overlay true, hides_chrome true (caption pointer-shown),
    // chrome rows are the page's own pixels.
    let preview_overlay = pin_overlay_chrome(Some(MediaType::Pdf), false, false);
    assert!(
        preview_overlay,
        "a Preview Mode PDF is a shaped page with its chrome over it, not a viewer's band"
    );
    assert_eq!(pin_frame(Some(MediaType::Pdf), false), PinFrame::Shaped);
    assert!(
        pin_hides_chrome(Some(MediaType::Pdf), false, false),
        "so its caption comes and goes with the pointer, exactly as a picture's does"
    );
    assert!(
        !chrome_rows_are_hit_testable(preview_overlay),
        "and the rows its chrome is drawn in are the page's own pixels rather than a claim"
    );

    // Viewer box = band inset by `logical_px(dpi, PIN_DOCUMENT_MARGIN_PIXELS)` on every side, per DPI.
    let band = (100, 200, 500, 620);
    for dpi in [96, 120, 144, 192] {
        let margin = logical_px(dpi, PIN_DOCUMENT_MARGIN_PIXELS);
        let area = the_documents_area(band, dpi);

        assert_eq!(
            (area.x, area.y),
            (band.0 + margin, band.1 + margin),
            "at {dpi} dpi"
        );
        assert_eq!(area.width, band.2 - band.0 - 2 * margin, "at {dpi} dpi");
        assert_eq!(area.height, band.3 - band.1 - 2 * margin, "at {dpi} dpi");
    }

    // Margin (8 logical px) >= `pin_resize_edge`'s border (8 logical px): left, right and bottom
    // margins are resize edges; the top margin sits below the caption (the window's drag area)
    // (`pin_resize_edge`, `pinned_press`).
    let dpi = 96;
    let (width, height) = (400, 400);
    let margin = logical_px(dpi, PIN_DOCUMENT_MARGIN_PIXELS);
    assert!(
        margin >= logical_px(dpi, PIN_RESIZE_BORDER_PIXELS).max(2),
        "the margin is at least the band a press on an edge is found in: {margin} wide"
    );

    let middle = height / 2;
    for x in [0, margin - 1] {
        let edge = pin_resize_edge((width, height), dpi, x, middle).expect("the left margin");
        assert!(edge.left && !edge.right, "column {x} is the left edge");
    }
    for x in [width - margin, width - 1] {
        let edge = pin_resize_edge((width, height), dpi, x, middle).expect("the right margin");
        assert!(edge.right && !edge.left, "column {x} is the right edge");
    }
    for y in [height - margin, height - 1] {
        let edge = pin_resize_edge((width, height), dpi, width / 2, y).expect("the bottom margin");
        assert!(edge.bottom && !edge.top, "row {y} is the bottom edge");
    }
}

/// Full-Mode PDF take-up keeps the hover's fitted media box as `content` and grows the window by `caption` above it (`pinned_window_box_of`); `PinFrame::Free` means no shape refit changes the arriving size (`pin_frame`).
#[test]
fn a_document_is_taken_up_at_the_boxes_page_and_a_caption_above_it() {
    let _room = the_room_to_itself();
    let _reader = PdfFullMode::stood_at(true);
    clear_the_next_pins_document_mode();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(320, 240);
        media.media_type = MediaType::Pdf;
        *current = Some(media);
    }

    let fitted = (100, 80, 420, 320);
    let document = take_up_pinned_window(&PathBuf::from("document.pdf"), fitted);

    assert!(!document.overlay, "a document's chrome is in bands");
    assert_eq!(document.frame, PinFrame::Free);
    assert_eq!(
        (
            document.content.2 - document.content.0,
            document.content.3 - document.content.1
        ),
        (fitted.2 - fitted.0, fitted.3 - fitted.1),
        "the page is taken up at the box its hover fitted it into"
    );

    let window = document.window_box();
    assert_eq!(
        (window.2 - window.0, window.3 - window.1),
        (
            document.content.2 - document.content.0,
            document.content.3 - document.content.1 + document.caption
        ),
        "and the window around it is that box with the caption's band above it"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Preview-Mode PDF takes up as `PinFrame::Shaped` with overlay chrome (window == media box), and a right-edge drag scales both sides, keeping the page's aspect ratio.
///
/// WHY: a `Free` frame resized one edge alone and stretched the page raster; a shaped frame behaves like a picture's resize (`pin_frame`).
#[test]
fn a_preview_mode_pdf_is_taken_up_shaped_and_resized_as_its_page() {
    let _room = the_room_to_itself();
    let _reader = PdfFullMode::stood_at(false);
    clear_the_next_pins_document_mode();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(320, 240);
        media.media_type = MediaType::Pdf;
        *current = Some(media);
    }

    let fitted = (100, 80, 420, 320);
    let page = take_up_pinned_window(&PathBuf::from("document.pdf"), fitted);
    assert_eq!(
        page.frame,
        PinFrame::Shaped,
        "a Preview Mode PDF's page is a raster of the page's own shape, so its frame is shaped"
    );
    assert!(
        page.overlay,
        "its chrome is drawn over the page rather than in strips around Chromium's viewer"
    );
    assert!(
        page.hides_chrome,
        "and the caption comes and goes with the pointer, as every picture's does"
    );
    assert_eq!(
        page.window_box(),
        fitted,
        "so the window is the page's own box with its chrome drawn over it"
    );

    // 320x240 page, right edge +160 px: Shaped scales both axes -> 480x360 (4:3); a Free frame would
    // produce 480x240.
    let resized = dragged_overlay(
        page.content,
        page.frame,
        edge(false, false, true, false),
        160,
        0,
        page.overlay,
    );
    assert_eq!(
        (resized.2 - resized.0, resized.3 - resized.1),
        (480, 360),
        "the page keeps its aspect ratio when an edge is dragged"
    );
    assert_eq!(
        (resized.2 - resized.0) * 3,
        (resized.3 - resized.1) * 4,
        "which is still the page's own shape"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}
/// With the pin's Full-Mode flag off (`PdfFullMode::stood_at(false)`), `the_document_holds_the_band` is false and a PDF pin composes its raster page into `pinned_band_rows` (below the caption), while caption rows carry the `[1, 1, 1, 1]` claim (`render_pinned_preview_at`).
///
/// WHY: fitting the page into the whole window would draw it under its own caption; an overlay kind would draw the page over the caption rows instead.
#[test]
fn a_pinned_documents_raster_fills_the_band_the_strips_leave() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let page = [200u8, 200, 200, 255];
    let content = (100, 80, 220, 300);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.dpi = 96;
    pin.frame = PinFrame::Free;
    pin.overlay = false;
    pin.zoom = None;
    pin.transport_bar = false;
    let caption = pin.caption;
    stand_pin(Some(pin));

    // Draws the raster road: the standing pin's `PIN_DOCUMENT_FULL` is forced false (`PdfFullMode`)
    // so `the_document_holds_the_band` does not hand the band to Chromium's viewer, rather than
    // depending on the machine's `pdf_full_mode` default (true).
    let reader = PdfFullMode::stood_at(false);

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(static_image_media(
            Arc::new(ImageFrame::new(page.repeat(120 * 220), 120, 220, 0)),
            MediaType::Pdf,
        ));
    }

    let hwnd = HWND(0x1000 as *mut _);
    unsafe { render_pinned_preview_at(hwnd, content.0, content.1) };

    let (width, height) = the_pins_window_size();
    let painted = the_painted_surface(hwnd, width, height);
    for row in 0..caption as usize {
        assert_eq!(
            surface_pixel(&painted, (width as u32, height as u32), row, 0),
            [1, 1, 1, 1],
            "row {row} is the caption's band, and a press on it is the pin's"
        );
    }
    for row in [caption as usize, height as usize - 1] {
        assert_eq!(
            surface_pixel(&painted, (width as u32, height as u32), row, 0),
            page,
            "row {row} is the page's: the raster lands on the media's rows and not the window's"
        );
    }

    drop(reader);

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// An overlay `.png`/`.apng` whose band is fully transparent still hit-tests across caption, transport and picture rows: alpha-0 pixels become the `[1, 1, 1, 1]` claim; `compose_preview_row(claim_the_empty = true)` for the band and `claim_the_holes` for drawn chrome rows (`chrome_rows_are_hit_testable(false)`).
///
/// CONTRACT: painted pixels stay the picture's own premultiplied coverage (`[255, 255, 255, 128]` -> `[128, 128, 128, 128]`); only alpha-0 pixels are claimed. Frame is band-sized and full-band (row-for-row compose road), drawn over `Background -> Image` transparent (the backdrop the bug was reported with).
#[test]
fn a_picture_transparent_under_its_chrome_still_answers_its_caption_and_its_bar() {
    let _room = the_room_to_itself();
    let _stood = BandBackdrops::stood_at(
        TransparentBackground::Transparent,
        TransparentBackground::Black,
    );
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 220, 300);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.dpi = 96;
    pin.frame = PinFrame::Shaped;
    pin.overlay = true;
    pin.zoom = None;
    pin.transport_bar = true;
    let caption = pin.caption;
    stand_pin(Some(pin));

    let (width, height) = the_pins_window_size();
    let transport = pinned_transport_height(96, true);
    assert!(
        caption > 0 && transport > 0,
        "the pin owes both strips, so both rows are asserted"
    );

    // Fully transparent APNG in the band's own size: every pixel alpha 0.
    let (band_width, band_height) = (width.max(1) as u32, height.max(1) as u32);
    let blank = [0u8; 4].repeat(band_width as usize * band_height as usize);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(static_image_media(
            Arc::new(ImageFrame::new(blank, band_width, band_height, 0)),
            MediaType::AnimatedApng,
        ));
    }

    let hwnd = HWND(0x1000 as *mut _);
    unsafe { render_pinned_preview_at(hwnd, content.0, content.1) };

    let painted = the_painted_surface(hwnd, width, height);
    for row in 0..caption as usize {
        for column in 0..width as usize {
            assert_eq!(
                surface_pixel(&painted, (width as u32, height as u32), row, column),
                &[1, 1, 1, 1],
                "row {row} column {column} of the caption is the pin's own claim rather than a hole \
                 the press falls through"
            );
        }
    }
    for row in (height - transport) as usize..height as usize {
        for column in 0..width as usize {
            assert_eq!(
                surface_pixel(&painted, (width as u32, height as u32), row, column),
                &[1, 1, 1, 1],
                "row {row} column {column} of the transport bar is the pin's own claim"
            );
        }
    }
    assert_eq!(
        surface_pixel(
            &painted,
            (width as u32, height as u32),
            caption as usize,
            0
        ),
        &[1, 1, 1, 1],
        "and so is the picture's own band between them: there is no row of a pin the desktop shows \
         through when the chrome is up"
    );

    // Half-alpha white: the picture's own premultiplied pixel ([128, 128, 128, 128]) is left as
    // painted, not claimed.
    let half = [255u8, 255, 255, 128].repeat(band_width as usize * band_height as usize);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(static_image_media(
            Arc::new(ImageFrame::new(half, band_width, band_height, 0)),
            MediaType::AnimatedApng,
        ));
    }
    unsafe { render_pinned_preview_at(hwnd, content.0, content.1) };
    let painted = the_painted_surface(hwnd, width, height);
    let middle = surface_pixel(&painted, (width as u32, height as u32), caption as usize, 0);
    assert_eq!(
        middle,
        &[128, 128, 128, 128],
        "a pixel the picture painted is left as the picture's own premultiplied coverage, which is \
         what the compositor draws it from"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// `fill_band_opaque_with` paints rows `origin_y..origin_y + height` with an opaque premultiplied BGRA version of the palette RGB colour (`[r, g, b]` -> `[b, g, r, 255]`), leaving rows outside the band untouched.
///
/// WHY: the margin around a Full-Mode document viewer is the pin's visible frame in `palette.background` (caption colour) and must be opaque to claim presses; `render_pinned_preview_at` fills the whole band with it (`PIN_DOCUMENT_MARGIN_PIXELS`).
#[test]
fn a_documents_frame_is_painted_in_the_chromes_colour() {
    let (width, height) = (4u32, 6u32);
    let (origin_y, band_height) = (1u32, 3u32);
    let mut out = vec![0u8; (width * height * 4) as usize];

    // R = 10, G = 20, B = 30: output [30, 20, 10, 255] proves BGRA order.
    fill_band_opaque_with(&mut out, width, origin_y, band_height, [10, 20, 30]);

    for row in 0..height as usize {
        let in_band = row >= origin_y as usize && row < (origin_y + band_height) as usize;
        for column in 0..width as usize {
            assert_eq!(
                surface_pixel(&out, (width, height), row, column),
                if in_band {
                    [30, 20, 10, 255]
                } else {
                    [0, 0, 0, 0]
                },
                "row {row} column {column}: the band is the chrome's colour and opaque, and every \
                 row outside it is left as the caller left it"
            );
        }
    }
}

/// `resample_into_band` output equals a reference four-tap bilinear formula (`sample_bilinear` plus the `write_sampled_pixel` rules replicated below) pixel for pixel for all five modes: opaque sample plus non-opaque Transparent, Black, White and Checkerboard.
///
/// CONTRACT: the sampler's two row walks (scalar and SSE4.1, `walk_sampled_rows_scalar` / `walk_sampled_rows_sse41`) must compute the same arithmetic. The frame is not band-sized, `exact` lands fractional, and the frame overhangs all four band edges (`frame = (-4, -2, 30, 24)` in a 23x17 band).
#[test]
fn the_scaled_band_is_the_four_tap_sample_at_every_place_it_lands() {
    let (source_width, source_height) = (7u32, 5u32);
    let mut source = Vec::new();
    for index in 0..(source_width * source_height) as usize {
        let v = (index * 37 + 11) as u8;
        source.extend_from_slice(&[
            v,
            v.wrapping_mul(3),
            v.wrapping_add(91),
            180u8.wrapping_add((index * 13) as u8),
        ]);
    }

    let (band_width, band_height) = (23u32, 17u32);
    let (origin_y, surface_height) = (3u32, 20u32);
    let frame = (-4, -2, 30, 24);
    let exact = (-4.3f32, -2.7, 29.6, 23.4);

    let step_x = ((source_width as f64 / exact.2 as f64) * SAMPLE_ONE) as u64;
    let step_y = ((source_height as f64 / exact.3 as f64) * SAMPLE_ONE) as u64;
    let base_x =
        ((0.5 - (exact.0 - frame.0 as f32) as f64) * step_x as f64 - SAMPLE_ONE / 2.0) as i64;
    let base_y =
        ((0.5 - (exact.1 - frame.1 as f32) as f64) * step_y as f64 - SAMPLE_ONE / 2.0) as i64;
    let row_bytes = source_width as usize * 4;

    let modes = [
        (true, TransparentBackground::Black),
        (false, TransparentBackground::Transparent),
        (false, TransparentBackground::Black),
        (false, TransparentBackground::White),
        (false, TransparentBackground::Checkerboard),
    ];

    for (opaque, background) in modes {
        let mut out = vec![0u8; (band_width * surface_height * 4) as usize];
        resample_into_band(
            &source,
            (source_width, source_height),
            (band_width, band_height),
            background,
            opaque,
            BandTarget {
                out: &mut out,
                width: band_width,
                origin_y,
                height: band_height,
                frame,
                exact,
            },
        );

        let mut expected = vec![0u8; (band_width * surface_height * 4) as usize];
        for y in 0..band_height {
            let offset_y = y as i32 - frame.1;
            if offset_y < 0 || offset_y >= frame.3 {
                continue;
            }
            let sy = (offset_y as i64 * step_y as i64 + base_y).max(0) as u64;
            let top_row = ((sy >> 32) as usize).min(source_height as usize - 1);
            let bottom_row = (top_row + 1).min(source_height as usize - 1);
            let wy = ((sy >> 24) & 0xFF) as u32;
            let top = &source[top_row * row_bytes..top_row * row_bytes + row_bytes];
            let bottom = &source[bottom_row * row_bytes..bottom_row * row_bytes + row_bytes];

            for x in 0..band_width {
                let offset_x = x as i32 - frame.0;
                if offset_x < 0 || offset_x >= frame.2 {
                    continue;
                }
                let sx = (offset_x as i64 * step_x as i64 + base_x).max(0) as u64;
                let left = ((sx >> 32) as usize).min(source_width as usize - 1);
                let right = (left + 1).min(source_width as usize - 1);
                let wx = ((sx >> 24) & 0xFF) as u32;
                let [b, g, r, a] = sample_bilinear(top, bottom, left * 4, right * 4, wx, wy);
                let at = ((origin_y + y) * band_width + x) as usize * 4;
                let pixel = &mut expected[at..at + 4];

                if opaque {
                    pixel.copy_from_slice(&[b, g, r, a]);
                } else {
                    match background {
                        TransparentBackground::Transparent => {
                            if a == 0 {
                                pixel.copy_from_slice(&[1, 1, 1, 1]);
                            } else {
                                let alpha = a as u32;
                                pixel[0] = ((b as u32 * alpha + 127) / 255) as u8;
                                pixel[1] = ((g as u32 * alpha + 127) / 255) as u8;
                                pixel[2] = ((r as u32 * alpha + 127) / 255) as u8;
                                pixel[3] = a;
                            }
                        }
                        TransparentBackground::Black => {
                            blend_pixel_over(&[b, g, r, a], pixel, 0, 0, 0)
                        }
                        TransparentBackground::White => {
                            blend_pixel_over(&[b, g, r, a], pixel, 255, 255, 255)
                        }
                        TransparentBackground::Checkerboard => {
                            let (square_r, square_g, square_b) = checkerboard_color(x, y);
                            blend_pixel_over(
                                &[b, g, r, a],
                                pixel,
                                square_b as u32,
                                square_g as u32,
                                square_r as u32,
                            )
                        }
                    }
                }
            }
        }

        assert_eq!(
            out, expected,
            "opaque={opaque} background={background:?}: the scaled band is the four-tap sample \
             at every place it lands"
        );
    }
}
