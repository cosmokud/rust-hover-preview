use super::*;

// `Text → Render HTML` switch (`render_html`), stood by the page tests below; guard in
// `src/ui/preview_window/tests/pin_keys.rs::RenderHtml`.
use super::pin_keys::RenderHtml;

/// Builds a `KeyboardPlacement` for one item: `follow_cursor: false` (`Best Position`), own-size
/// `Percent(100)` scale, `bypass_placement: false`. `columns` feeds `row_shaped` in
/// `compute_keyboard_layout` (a row needs `columns && width >= height * 4`). XREF:
/// `src/ui/preview_window/layout.rs::KeyboardPlacement`.
fn keyboard_placement(
    item: (i32, i32, i32, i32),
    avoid: Option<ScreenRegion>,
    columns: bool,
) -> KeyboardPlacement {
    KeyboardPlacement {
        item_rect: item,
        avoid,
        columns,
        orig_dims: (400, 300),
        follow_cursor: false,
        bypass_placement: false,
        preview_scale: PreviewScale::Percent(100),
    }
}

/// A keyboard row (`columns == true`, width >= 4 * height) is placed just past `avoid.right`:
/// `Placement -> Avoid -> Details` clears every column (`pos_x = region_right + gap`), `Filename`
/// only the drawn name, leaving columns after the name coverable; a narrower region leaves more of
/// the row for the preview.
#[test]
fn a_keyboard_rows_tail_begins_at_the_region_it_is_kept_off() {
    let row = (0, 100, 1000, 140);

    let past_the_name = compute_keyboard_layout(
        keyboard_placement(row, Some((20, 104, 120, 136)), true),
        bounds(),
        TEST_DPI,
    )
    .expect("a placement past the name");

    let past_every_column = compute_keyboard_layout(
        keyboard_placement(row, Some((20, 104, 900, 136)), true),
        bounds(),
        TEST_DPI,
    )
    .expect("a placement past the row's columns");

    assert_eq!(past_the_name.pos_x, 130, "just past the name");
    assert_eq!(past_every_column.pos_x, 910, "just past the columns");
    assert!(
        past_the_name.pos_x < past_every_column.pos_x,
        "a narrower region leaves more of the row to be covered"
    );
}

/// A row is placed from its `Avoid` region's right edge, not its box's right edge: a `Details` row
/// 420 px wide in the 1000 px work area, text in the left end, regions for the name (right 180),
/// `Name` column (220) and all columns (418) each give `pos_x = region_right + gap`. Read as a box
/// it would anchor at `item_rect.right + gap` (430) for every region.
#[test]
fn a_rows_placement_is_measured_from_the_region_whatever_the_window_is() {
    let row = (0, 100, 420, 124);
    let gap = logical_px(TEST_DPI, KEYBOARD_GAP_PIXELS);

    // (region, region.right, label): name box, `Name` column, all columns.
    let regions = [
        ((12, 103, 180, 122), 180, "past the name"),
        ((12, 103, 220, 122), 220, "past the `Name` column"),
        ((12, 103, 418, 122), 418, "past the row's columns"),
    ];

    for (region, region_right, what) in regions {
        let layout = compute_keyboard_layout(
            keyboard_placement(row, Some(region), true),
            bounds(),
            TEST_DPI,
        )
        .unwrap_or_else(|| panic!("a placement {what}"));

        assert_eq!(layout.pos_x, region_right + gap, "{what}");
    }

    // Name-region placement (190) is inside the row (right edge 420); box placement (430) is not.
    let past_the_name = compute_keyboard_layout(
        keyboard_placement(row, Some((12, 103, 180, 122)), true),
        bounds(),
        TEST_DPI,
    )
    .expect("a placement past the name");

    assert!(
        past_the_name.pos_x < row.2,
        "the name's tail is inside the row: {} against the row's own edge {}",
        past_the_name.pos_x,
        row.2
    );
}

/// A box item (label under an icon: not row-shaped) anchors at the item rect's edges, not the label
/// inside it: `pos_x = item_rect.right + gap` whether `avoid` is the label or `None` (no overlap
/// past the item edge, so `avoiding_text` leaves it).
#[test]
fn a_box_items_tail_is_its_own_edge_and_not_its_labels() {
    let tile = (0, 100, 120, 220);
    let label = (25, 190, 95, 206);
    let gap = logical_px(TEST_DPI, KEYBOARD_GAP_PIXELS);

    for avoid in [Some(label), None] {
        let layout =
            compute_keyboard_layout(keyboard_placement(tile, avoid, false), bounds(), TEST_DPI)
                .expect("a placement beside the tile");

        assert_eq!(layout.pos_x, tile.2 + gap, "just past the tile's own edge");
    }
}

/// A row-shaped item with `avoid: None` falls through to middle anchoring:
/// `compute_keyboard_layout` anchors a tailless row at `(item_left + item_right) / 2` (like a
/// mouse hover) and `Best Position` places past it (`pos_x = 500 + gap`); the preview may cover
/// the row.
/// Production keyboard hovers pass `Some` (`Placement -> Avoid -> Nothing` reads as `Filename`; see
/// `src/shell/explorer_hook/views.rs::HoveredItem::keyboard_avoid_box`).
#[test]
fn a_keyboard_row_with_nothing_kept_off_is_placed_by_position_alone() {
    let layout = compute_keyboard_layout(
        keyboard_placement((0, 100, 1000, 140), None, true),
        bounds(),
        TEST_DPI,
    )
    .expect("a placement");

    assert_eq!(layout.pos_x, 510, "half the row's width, and the gap");
}

/// A page-like kind follows its own display-room scale via `fit_reduced`: `FitToScreen` and
/// `Percent(n >= 100)` become `FitToScreen`; `Percent(n < 100)` becomes `FitToScreenReduced(n)`
/// (room reduced, not ignored). PDF follows `ebook_scale` (`Ebook`), a drawn document follows
/// `document_scale` (`Document`); `picture` moves neither. Test pins `.pdf`/`ebook_scale` with
/// `picture` varied to 400%.
#[test]
fn a_page_takes_the_room_the_display_has() {
    let pdf = PathBuf::from(r"C:\docs\report.pdf");
    let vector_scale = DEFAULT_VECTOR_SCALE;
    let document_scale = PreviewScale::Percent(75);

    for configured in [
        PreviewScale::FitToScreen,
        PreviewScale::Percent(100),
        PreviewScale::Percent(200),
        PreviewScale::Percent(400),
    ] {
        assert_eq!(
            effective_preview_scale(
                &pdf,
                HoverScales {
                    picture: configured,
                    ebook: configured,
                    vector: vector_scale,
                    document: document_scale,
                    ..hover_scales()
                }
            ),
            PreviewScale::FitToScreen
        );
    }

    assert_eq!(
        effective_preview_scale(
            &pdf,
            HoverScales {
                picture: PreviewScale::Percent(400),
                ebook: PreviewScale::Percent(50),
                vector: vector_scale,
                document: document_scale,
                ..hover_scales()
            }
        ),
        PreviewScale::FitToScreenReduced(50)
    );
    assert_eq!(
        effective_preview_scale(
            &pdf,
            HoverScales {
                picture: PreviewScale::Percent(400),
                ebook: PreviewScale::Percent(25),
                vector: vector_scale,
                document: document_scale,
                ..hover_scales()
            }
        ),
        PreviewScale::FitToScreenReduced(25),
        "a page follows its own share of the display, whatever the picture scale says"
    );
    assert_eq!(
        effective_preview_scale(
            &pdf,
            HoverScales {
                picture: PreviewScale::Percent(400),
                ebook: PreviewScale::FitToScreen,
                vector: vector_scale,
                document: document_scale,
                ..hover_scales()
            }
        ),
        PreviewScale::FitToScreen
    );
}

/// An SVG drawing's `vector_scale` (`fit_reduced`): `FitToScreen` is the whole room; 75/50/25/10%
/// -> `FitToScreenReduced(n)`; a config share off the menu (60%) is honored. `Percent(100)`,
/// `Percent(400)` and `FitToScreen` all mean the whole room; `picture` scale does not move it.
#[test]
fn a_document_is_drawn_at_its_share_of_the_room() {
    let svg = PathBuf::from(r"C:\art\clock.svg");
    let configured = PreviewScale::Percent(100);
    let ebook = PreviewScale::FitToScreen;

    assert_eq!(
        effective_preview_scale(
            &svg,
            HoverScales {
                picture: configured,
                vector: PreviewScale::FitToScreen,
                ebook,
                ..hover_scales()
            }
        ),
        PreviewScale::FitToScreen
    );
    for percent in [75, 50, 25, 10] {
        assert_eq!(
            effective_preview_scale(
                &svg,
                HoverScales {
                    picture: configured,
                    vector: PreviewScale::Percent(percent),
                    ebook,
                    ..hover_scales()
                }
            ),
            PreviewScale::FitToScreenReduced(percent),
            "{percent}% of the room"
        );
    }

    assert_eq!(
        effective_preview_scale(
            &svg,
            HoverScales {
                picture: configured,
                vector: PreviewScale::Percent(60),
                ebook,
                ..hover_scales()
            }
        ),
        PreviewScale::FitToScreenReduced(60),
        "a share the menu does not offer is the share it is"
    );

    for configured in [
        PreviewScale::FitToScreen,
        PreviewScale::Percent(100),
        PreviewScale::Percent(400),
    ] {
        assert_eq!(
            effective_preview_scale(
                &svg,
                HoverScales {
                    picture: configured,
                    vector: PreviewScale::Percent(100),
                    ebook,
                    ..hover_scales()
                }
            ),
            PreviewScale::FitToScreen,
            "asking for the whole room or more is the whole room"
        );
    }
}

/// `src/ui/preview_window/dimensions.rs::audio_box_room` for `audio_scale` share
/// `s = min(target_scale, 1.0)`:
/// - `width = round(s * work_width) + 2 * padding`, padding from `TextMetrics::new(dpi,
///   audio_font_scale_percent(scale))` (card's own margin at that font size);
/// - `height = round(s * work_height)` (only the too-short-room guard; card height is
///   content-driven);
/// - `font_scale_percent = round(125 * s / 0.10)` (`DEFAULT_TEXT_FONT_SCALE_PERCENT` scaled from
///   the 10% anchor `DEFAULT_AUDIO_SCALE_PERCENT`).
///
/// UNIT: px, percent.
#[test]
fn a_sound_is_laid_out_over_its_share_of_the_display() {
    let display = ScreenBounds {
        left: 0,
        top: 0,
        right: 3440,
        bottom: 1440,
    };

    for (percent, room, font) in [
        (5, (188, 72), 63),
        (10, (374, 144), 125),
        (15, (562, 216), 188),
        (20, (748, 288), 250),
        (25, (936, 360), 313),
    ] {
        let answered =
            dimensions::audio_box_room(display, PreviewScale::Percent(percent), TEST_DPI);
        assert_eq!(
            (answered.width, answered.height),
            room,
            "{percent}% of a 3440x1440 work area"
        );
        assert_eq!(
            answered.font_scale_percent, font,
            "{percent}% of a 3440x1440 work area builds its card at {font}%"
        );
    }
}

/// A font specimen follows its own `font_scale` display-room share (`fit_reduced`), independent of
/// picture/vector/ebook/document: default `Percent(DEFAULT_FONT_SCALE_PERCENT)` (50) ->
/// `FitToScreenReduced(50)`; 75/50/25/10 -> `FitToScreenReduced(n)`; `FitToScreen`/`>=100%` ->
/// `FitToScreen`.
#[test]
fn a_specimen_is_drawn_at_its_share_of_the_room() {
    let font = PathBuf::from(r"C:\fonts\Inter-Regular.woff2");
    let picture = PreviewScale::Percent(400);
    let ebook = PreviewScale::FitToScreen;
    let vector = PreviewScale::Percent(75);

    assert_eq!(
        effective_preview_scale(
            &font,
            HoverScales {
                picture,
                vector,
                ebook,
                ..hover_scales()
            }
        ),
        PreviewScale::FitToScreenReduced(DEFAULT_FONT_SCALE_PERCENT),
        "a specimen starts at half the room, whatever the other kinds are set to"
    );

    for percent in [75, 50, 25, 10] {
        assert_eq!(
            effective_preview_scale(
                &font,
                HoverScales {
                    picture,
                    vector,
                    ebook,
                    font: PreviewScale::Percent(percent),
                    ..hover_scales()
                }
            ),
            PreviewScale::FitToScreenReduced(percent),
            "{percent}% of the room"
        );
    }

    for configured in [
        PreviewScale::FitToScreen,
        PreviewScale::Percent(100),
        PreviewScale::Percent(400),
    ] {
        assert_eq!(
            effective_preview_scale(
                &font,
                HoverScales {
                    picture,
                    vector,
                    ebook,
                    font: configured,
                    ..hover_scales()
                }
            ),
            PreviewScale::FitToScreen,
            "asking for the whole room or more is the whole room"
        );
    }

    // Non-font `.png`: follows `picture` (`Percent(200)`), not `font` (`Percent(10)`).
    let png = PathBuf::from(r"C:\art\photo.png");
    assert_eq!(
        effective_preview_scale(
            &png,
            HoverScales {
                picture: PreviewScale::Percent(200),
                vector,
                ebook,
                font: PreviewScale::Percent(10),
                ..hover_scales()
            }
        ),
        PreviewScale::Percent(200)
    );
}

/// `vector_scale` and `picture_scale` are separate settings: `.svg` with default `vector_scale`
/// (`FitToScreen`) stays `FitToScreen` whatever `document`/`ebook`/`font` say; `.png` follows
/// `picture` (`Percent(200)`) whatever those say.
#[test]
fn a_documents_size_is_not_the_pictures_setting() {
    let svg = PathBuf::from(r"C:\art\clock.svg");
    let picture = PreviewScale::Percent(100);

    assert_eq!(
        effective_preview_scale(
            &svg,
            HoverScales {
                picture,
                vector: DEFAULT_VECTOR_SCALE,
                ebook: PreviewScale::Percent(25),
                document: PreviewScale::Percent(75),
                font: PreviewScale::Percent(10),
                ..hover_scales()
            }
        ),
        PreviewScale::FitToScreen,
        "a document follows its own share, not a page's"
    );

    // `.png` follows `picture` (`Percent(200)`), not `vector`/`ebook`/`document`/`font`.
    let png = PathBuf::from(r"C:\art\photo.png");
    assert_eq!(
        effective_preview_scale(
            &png,
            HoverScales {
                picture: PreviewScale::Percent(200),
                vector: PreviewScale::FitToScreen,
                ebook: PreviewScale::Percent(25),
                document: PreviewScale::Percent(75),
                font: PreviewScale::Percent(10),
                ..hover_scales()
            }
        ),
        PreviewScale::Percent(200)
    );
}

/// `FitToScreenReduced(n)` multiplies the fitted scale by `n/100` (`scale_in_room` `fit_share`), so
/// it grows with the room; `Percent(n)` is n% of the media's own size, capped at the fit.
/// UNIT: integer px after `scale_dimensions` rounds/clamps.
#[test]
fn reduces_the_fitted_size_by_the_configured_share() {
    // 800x600 in a 400x300 room: fit is 400x300; Reduced(50) -> 200x150, Reduced(25) -> 100x75.
    assert_eq!(
        scale_dimensions(800, 600, 400, 300, PreviewScale::FitToScreen),
        (400, 300)
    );
    assert_eq!(
        scale_dimensions(800, 600, 400, 300, PreviewScale::FitToScreenReduced(50)),
        (200, 150)
    );
    assert_eq!(
        scale_dimensions(800, 600, 400, 300, PreviewScale::FitToScreenReduced(25)),
        (100, 75)
    );

    // Room 1900x1000 fits the media whole: Percent(50) -> 400x300; Reduced(50) halves the room to
    // 950x500 -> 667x500.
    assert_eq!(
        scale_dimensions(800, 600, 1900, 1000, PreviewScale::Percent(50)),
        (400, 300)
    );
    assert_eq!(
        scale_dimensions(800, 600, 1900, 1000, PreviewScale::FitToScreenReduced(50)),
        (667, 500)
    );
}

/// A `Document` with no page yet (`office_preview::source_kind` == `SourceKind::None`) takes
/// `Percent(100)`: `WAITING_BOX` (36 px) is drawn at its own size, not fitted to the display (a fit
/// would make a display-sized square around the spinner).
#[test]
fn a_document_with_no_page_yet_waits_in_the_spinners_own_box() {
    let waiting = PathBuf::from(r"C:\docs\not-rendered-yet.docx");
    let scale = effective_preview_scale(
        &waiting,
        HoverScales {
            picture: PreviewScale::Percent(400),
            vector: DEFAULT_VECTOR_SCALE,
            ebook: PreviewScale::Percent(25),
            document: PreviewScale::Percent(10),
            font: PreviewScale::Percent(DEFAULT_FONT_SCALE_PERCENT),
            ..hover_scales()
        },
    );

    assert_eq!(scale, PreviewScale::Percent(100));
    assert_eq!(
        scale_dimensions(
            office_preview::WAITING_BOX,
            office_preview::WAITING_BOX,
            1920,
            1080,
            scale,
        ),
        (office_preview::WAITING_BOX, office_preview::WAITING_BOX)
    );
}

/// `bitmap_at_display_scale` (workbook raster fallback, no page can be exported): `FitToScreen` ->
/// `Percent(100)` (own pixels; `scale_in_room` caps `Percent` at the fit, so a bitmap is never
/// enlarged to fill the screen); `Percent(n)` and `FitToScreenReduced(n)` -> `Percent(n)` (n% of
/// the bitmap's own size). UNIT: percent of own pixels.
#[test]
fn a_bitmap_follows_a_pages_share_without_being_enlarged() {
    for percent in [75, 50, 25, 10] {
        assert_eq!(
            bitmap_at_display_scale(PreviewScale::Percent(percent)),
            PreviewScale::Percent(percent),
            "{percent}% of the picture"
        );
        assert_eq!(
            bitmap_at_display_scale(PreviewScale::FitToScreenReduced(percent)),
            PreviewScale::Percent(percent),
            "{percent}% of the fitted picture"
        );
    }

    assert_eq!(
        bitmap_at_display_scale(PreviewScale::FitToScreen),
        PreviewScale::Percent(100),
        "the whole room is the picture at its own size"
    );
}

/// `render_loading_frame` is a transparent BGRA box with a white 270-degree arc and dark halo
/// (`src/ui/preview_window/loading_paint.rs::render_loading_frame`): corner alpha 0, arc alpha
/// > 200, tail/halo alpha 1..=200.
#[test]
fn draws_the_spinner_without_a_box_around_it() {
    let frame = render_loading_frame(64, 64, 0.0);
    assert_eq!(frame.len(), 64 * 64 * 4);

    // Corners transparent: no backdrop outside the ring and halo.
    for corner in [0usize, 63, 64 * 63, 64 * 64 - 1] {
        assert_eq!(&frame[corner * 4..corner * 4 + 4], &[0, 0, 0, 0]);
    }

    // Some pixel is near-opaque (arc); some are partial (tail/halo fade).
    let alphas: Vec<u8> = frame
        .as_chunks::<4>()
        .0
        .iter()
        .map(|pixel| pixel[3])
        .collect();
    assert!(alphas.iter().any(|&alpha| alpha > 200), "the arc is drawn");
    assert!(
        alphas.iter().any(|&alpha| (1..=200).contains(&alpha)),
        "the halo and the tail fade rather than fill"
    );
}

/// `WAITING_BOX` (36) is the spinner frame's own size: over a quarter-turn sweep, arc and halo
/// reach within 2 px of all four edges, so a frame placed at the pointer is the spinner, not an
/// empty box around one.
#[test]
fn the_waiting_frame_is_the_size_of_the_spinner_in_it() {
    let side = office_preview::WAITING_BOX as usize;
    let (mut min_x, mut min_y) = (side, side);
    let (mut max_x, mut max_y) = (0, 0);

    // One frame inks only its 270-degree span; sample four quarter angles (0/90/180/270) so every
    // edge is reached.
    for quarter in 0..4 {
        let angle = quarter as f32 * std::f32::consts::FRAC_PI_2;
        let frame = render_loading_frame(side as u32, side as u32, angle);
        for (index, pixel) in frame.as_chunks::<4>().0.iter().enumerate() {
            if pixel[3] == 0 {
                continue;
            }
            let (x, y) = (index % side, index / side);
            min_x = min_x.min(x);
            min_y = min_y.min(y);
            max_x = max_x.max(x);
            max_y = max_y.max(y);
        }
    }

    // 2 px tolerance covers the anti-aliased outer halo fade.
    assert!(
        min_x <= 2 && min_y <= 2,
        "the spinner reaches its frame's near edges, {min_x} and {min_y} of {side}"
    );
    assert!(
        max_x >= side - 3 && max_y >= side - 3,
        "and its far ones, {max_x} and {max_y} of {side}"
    );
}

/// `PendingLoad::spinner_due` = `!spinner_shown && !upgrade && started.elapsed() >= spinner_delay`.
/// GOTCHA: an upgrade never shows the spinner (current frame stays until the page replaces it);
/// delay 0 puts it up at once; `spinner_delay` comes from `spinner_delay_ms` (`load_spinner_delay`,
/// default `DEFAULT_SPINNER_DELAY_MS` = 250), same for every wait kind.
#[test]
fn puts_the_spinner_up_once_the_load_has_run_for_the_delay() {
    let load = |age: Duration, delay: Duration, upgrade: bool| PendingLoad {
        generation: 1,
        hide_epoch: 0,
        path: PathBuf::new(),
        started: Instant::now() - age,
        pos_x: 0,
        pos_y: 0,
        width: 64,
        height: 64,
        room: (1920, 1040),
        spinner_shown: false,
        spinner_delay: delay,
        spinner_pos: (0, 0),
        spinner_side: office_preview::WAITING_BOX,
        placement: None,
        hover_chrome_bar: HoverChromeBar::None,
        hover_info_panel: None,
        upgrade,
        awaiting_engine: false,
        engine_drawn: false,
    };
    let default_delay = Duration::from_millis(DEFAULT_SPINNER_DELAY_MS);

    // Elapsed < delay: not due; elapsed >= delay: due.
    assert!(!load(Duration::from_millis(20), default_delay, false).spinner_due());
    assert!(load(default_delay, default_delay, false).spinner_due());

    // Zero delay: due at once; delay > elapsed: not due.
    assert!(load(Duration::ZERO, Duration::ZERO, false).spinner_due());
    assert!(!load(Duration::from_secs(1), Duration::from_secs(5), false).spinner_due());

    // `upgrade` never due, however old.
    assert!(!load(Duration::from_secs(10), default_delay, true).spinner_due());

    // Already shown: never due twice.
    let mut showing = load(Duration::from_secs(10), default_delay, false);
    showing.spinner_shown = true;
    assert!(!showing.spinner_due());
}

/// A failed hover ends as an `unplayable_media` cross in the wait box, stamped
/// `loading_start = now` and taken down by `failure_mark_due` after `FAILURE_MARK_MS` (3000 ms).
///
/// WHY read from `CURRENT_MEDIA`, not a loop timer: only `MediaType::Unplayable` with
/// `loading_start: Some` is a hover mark; a pin's failure cross is the same frame with
/// `loading_start: None`, and a replacement frame has another kind, so neither is taken down by a
/// hover clock.
#[test]
fn a_hover_that_comes_to_nothing_ends_as_a_mark_that_goes_after_three_seconds() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    assert!(
        !failure_mark_due(),
        "a window holding nothing is no mark to take down"
    );

    // `show_failure_mark` shape: `unplayable_media((spinner_side, spinner_side))` with
    // `loading_start = Some(now)`.
    let mut mark = unplayable_media((office_preview::WAITING_BOX, office_preview::WAITING_BOX));
    mark.loading_start = Some(Instant::now());
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(mark);
    }
    assert!(
        !failure_mark_due(),
        "a mark that has only just gone up is still being read"
    );

    // Pin cross: same frame with `loading_start == None` -> never due.
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.loading_start = None;
        }
    }
    assert!(
        !failure_mark_due(),
        "a mark nothing put a clock behind is never due, whichever window is holding it"
    );

    // `loading_start` older than `FAILURE_MARK_MS`: due.
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.loading_start = Some(Instant::now() - Duration::from_millis(FAILURE_MARK_MS));
        }
    }
    assert!(
        failure_mark_due(),
        "the answer has been read by then, so the mark goes"
    );

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// A page the WebView2 engine draws (`HoverFacts::html_drawn_by_the_engine`, `render_html` on)
/// keeps the `html_page_box` box `media_dimensions_of` gave it: `text_preview_layout` returns
/// `(layout, None)` instead of re-measuring as text (the engine wraps inside its box;
/// `src/ui/preview_window/video_hw.rs::html_page_box`).
///
/// With `Render HTML` off the same file is app-painted text: `text_preview_layout` re-measures it
/// at the layout width and returns `Some(size)` with the re-placed frame.
#[test]
fn a_page_the_engine_draws_keeps_the_box_it_was_measured_at() {
    // `RenderHtml` is process-wide config; `the_room_to_itself` serialises tests that stand it
    // (see `src/ui/preview_window/tests/pin_keys.rs::RenderHtml`).
    let _room = the_room_to_itself();

    // No WebView2 runtime (`src/engines/webview_preview/api.rs::can_draw` false): no engine page,
    // skip.
    if !webview_preview::can_draw() {
        return;
    }

    let folder = std::env::temp_dir().join("rust-hover-preview-engine-page");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a page.html");
    std::fs::write(&path, b"<!DOCTYPE html><p>a page of its own</p>").expect("a written page");

    // `render_html` defaults off; stand it true so the page is engine-drawn.
    let _on = RenderHtml::stood_at(true);

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let dpi = 96;

    let hover = HoverFacts::read(&path);
    assert!(
        hover.html_drawn_by_the_engine(),
        "the fixture is a page the switch hands to the engine"
    );

    let page = media_dimensions_of(&hover, &path, bounds, dpi, TEST_SCREEN_HEIGHT)
        .expect("the page's box");
    assert_eq!(
        page,
        html_page_box(),
        "a page the engine draws is measured at the page box rather than as text"
    );

    let placement = HoverPlacement {
        orig_dims: page,
        avoid: None,
        follow_cursor: false,
        bypass_placement: false,
        preview_scale: effective_preview_scale_of(&hover, hover.scales),
        at_the_pointer_corner: false,
    };
    let layout = compute_mouse_layout(900, 500, placement, bounds, dpi).expect("a layout");
    let placed = (
        layout.pos_x,
        layout.pos_y,
        layout.preview_w,
        layout.preview_h,
    );
    let place = |size: (u32, u32)| {
        compute_mouse_layout(
            900,
            500,
            HoverPlacement {
                orig_dims: size,
                ..placement
            },
            bounds,
            dpi,
        )
    };

    let (kept, size) =
        text_preview_layout(&hover, &path, layout, bounds, TEST_SCREEN_HEIGHT, place);
    assert_eq!(
        (kept.pos_x, kept.pos_y, kept.preview_w, kept.preview_h),
        placed,
        "the engine's page was laid out again as a page of text"
    );
    assert_eq!(
        size, None,
        "a page that was not measured hands no size back for the wait to re-place from"
    );

    let _off = RenderHtml::stood_at(false);
    let hover = HoverFacts::read(&path);
    assert!(
        !hover.html_drawn_by_the_engine(),
        "the switch is what makes the page the engine's, so its absence leaves a page of text"
    );

    // Recompute layout: the first `text_preview_layout` took `layout` by value.
    let layout = compute_mouse_layout(900, 500, placement, bounds, dpi).expect("a layout");

    let (kept, size) =
        text_preview_layout(&hover, &path, layout, bounds, TEST_SCREEN_HEIGHT, place);
    let size = size.expect("a page of text is measured");
    assert_ne!(
        size, page,
        "a page of text measured at the width the layout gave it is not the engine's page box"
    );
    assert_ne!(
        (kept.preview_w, kept.preview_h),
        (placed.2, placed.3),
        "and the frame that came back is placed again, the way every text preview is"
    );
}

fn assert_strictly_clear_of_cursor(layout: &PreviewLayout, cx: i32, cy: i32, gap: i32) {
    let left = layout.pos_x;
    let top = layout.pos_y;
    let right = layout.pos_x + layout.preview_w as i32;
    let bottom = layout.pos_y + layout.preview_h as i32;
    let clear = left >= cx + gap || right <= cx - gap || top >= cy + gap || bottom <= cy - gap;
    assert!(
        clear,
        "preview ({left},{top},{right},{bottom}) intrudes within {gap}px of cursor ({cx},{cy})"
    );
}

#[test]
fn bypass_placement_sizing_half_planes_avoid_and_no_double_shrink() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let gap = logical_px(TEST_DPI, POINTER_STANDOFF_PIXELS);

    let make = |orig_dims, preview_scale, avoid| HoverPlacement {
        orig_dims,
        avoid,
        follow_cursor: false,
        bypass_placement: true,
        preview_scale,
        at_the_pointer_corner: false,
    };

    // 50% By Screen with centered cursor: ~50% width (940x529), not 25% (470x264).
    let half_center = compute_mouse_layout(
        960,
        540,
        make((1920, 1080), PreviewScale::FitToScreenReduced(50), None),
        bounds,
        TEST_DPI,
    )
    .expect("layout");
    assert_eq!((half_center.preview_w, half_center.preview_h), (940, 529));
    assert_strictly_clear_of_cursor(&half_center, 960, 540, gap);

    // CONTRACT: `hover_load_target` in bypass returns the fitted box with `FitToScreen`, so
    // `scale_dimensions` does not apply `fit_share` a second time.
    let (load_w, load_h, load_scale) = hover_load_target(
        &half_center,
        PreviewScale::FitToScreenReduced(50),
        false,
        true,
        HoverChromeBar::None,
    );
    let rendered = scale_dimensions(1920, 1080, load_w, load_h, load_scale);
    assert_eq!(rendered, (940, 529));

    // 75% By Screen with cursor near left edge: exact 75% (1440x810).
    let edge_75 = compute_mouse_layout(
        100,
        540,
        make((1920, 1080), PreviewScale::FitToScreenReduced(75), None),
        bounds,
        TEST_DPI,
    )
    .expect("layout");
    assert_eq!((edge_75.preview_w, edge_75.preview_h), (1440, 810));
    assert_strictly_clear_of_cursor(&edge_75, 100, 540, gap);

    // 75% By Screen with centered cursor: max cursor-free fit with intact 16:9 ratio.
    let center_75 = compute_mouse_layout(
        960,
        540,
        make((1920, 1080), PreviewScale::FitToScreenReduced(75), None),
        bounds,
        TEST_DPI,
    )
    .expect("layout");
    assert_eq!((center_75.preview_w, center_75.preview_h), (940, 529));
    assert_strictly_clear_of_cursor(&center_75, 960, 540, gap);

    // By Own Size (Percent(50) of 1920x1080) near edge -> exact 960x540.
    let own_edge = compute_mouse_layout(
        100,
        540,
        make((1920, 1080), PreviewScale::Percent(50), None),
        bounds,
        TEST_DPI,
    )
    .expect("layout");
    assert_eq!((own_edge.preview_w, own_edge.preview_h), (960, 540));

    // Extreme wide panorama picks Below/Above (full width 1920x200).
    let wide = compute_mouse_layout(
        960,
        540,
        make((3840, 400), PreviewScale::FitToScreen, None),
        bounds,
        TEST_DPI,
    )
    .expect("layout");
    assert_eq!((wide.preview_w, wide.preview_h), (1920, 200));
    assert!(wide.pos_y >= 540 + gap || wide.pos_y + wide.preview_h as i32 <= 540 - gap);
    assert_strictly_clear_of_cursor(&wide, 960, 540, gap);

    // Extreme tall portrait picks Right/Left (full height 113x1080).
    let tall = compute_mouse_layout(
        960,
        540,
        make((400, 3840), PreviewScale::FitToScreen, None),
        bounds,
        TEST_DPI,
    )
    .expect("layout");
    assert_eq!((tall.preview_w, tall.preview_h), (113, 1080));
    assert!(tall.pos_x >= 960 + gap || tall.pos_x + tall.preview_w as i32 <= 960 - gap);
    assert_strictly_clear_of_cursor(&tall, 960, 540, gap);

    // Avoid region is completely ignored when bypass_placement is true.
    let with_avoid = compute_mouse_layout(
        100,
        540,
        make(
            (1920, 1080),
            PreviewScale::FitToScreenReduced(75),
            Some(AvoidRegion::column((120, 0, 1800, 1080))),
        ),
        bounds,
        TEST_DPI,
    )
    .expect("layout");
    assert_eq!(
        (
            with_avoid.pos_x,
            with_avoid.pos_y,
            with_avoid.preview_w,
            with_avoid.preview_h
        ),
        (
            edge_75.pos_x,
            edge_75.pos_y,
            edge_75.preview_w,
            edge_75.preview_h
        )
    );

    // Strict non-overlap & rcWork clamping across cursor positions (including edges/taskbar).
    for (cx, cy) in [
        (0, 0),
        (1920, 1080),
        (960, 540),
        (15, 540),
        (1910, 540),
        (960, 10),
        (960, 1075),
        (960, 1100),
    ] {
        let l = compute_mouse_layout(
            cx,
            cy,
            make((1920, 1080), PreviewScale::FitToScreenReduced(75), None),
            bounds,
            TEST_DPI,
        )
        .expect("layout");
        assert!(l.pos_x >= bounds.left && l.pos_x + l.preview_w as i32 <= bounds.right);
        assert!(l.pos_y >= bounds.top && l.pos_y + l.preview_h as i32 <= bounds.bottom);
        assert_strictly_clear_of_cursor(&l, cx, cy, gap);
    }

    // Keyboard layout bypass: ignores row/avoid, sizes against full rcWork, centered.
    let kb = compute_keyboard_layout(
        KeyboardPlacement {
            item_rect: (100, 200, 1200, 230),
            avoid: Some((100, 200, 900, 230)),
            columns: true,
            orig_dims: (1920, 1080),
            follow_cursor: true,
            bypass_placement: true,
            preview_scale: PreviewScale::FitToScreenReduced(75),
        },
        bounds,
        TEST_DPI,
    )
    .expect("kb layout");
    assert_eq!((kb.preview_w, kb.preview_h), (1440, 810));
    assert_eq!((kb.pos_x, kb.pos_y), (240, 135));
}
