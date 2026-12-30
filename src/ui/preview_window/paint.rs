//! Window painting for previews and pins: layered-surface placement, pinned band layout, and
//! the compose/copy/resample roads that fill a band.

use super::pin_trace::note_pin_trace;
use super::*;

thread_local! {
    /// GDI surface for a pinned sound's playlist band (`DibSurface` owns the DC).
    /// Size = window width x `playlist` rows, not the window's: only the band is painted.
    /// XREF: `src/ui/preview_window/pin_playlist.rs::paint_the_band`; peers in
    /// `src/ui/preview_window/surfaces.rs`.
    static PLAYLIST_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// GDI surface for tooltip-popup text: `panel_width x panel_height` (shadow excluded), kept
    /// between paints like `TOOLTIP_SURFACE` rather than reallocated per repaint.
    static TOOLTIP_POPUP_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// Premultiplied BGRA pixels the tooltip popup carries (`panel_width x (panel_height + shadow)`),
    /// kept between paints like `TOOLTIP_POPUP_SURFACE`.
    static TOOLTIP_POPUP_PIXELS: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
}

/// Free the thread-local paint buffers above (playlist surface, tooltip popup surface and pixels);
/// called only from `src/ui/preview_window.rs::release_idle_surfaces` when nothing is on screen.
pub(super) fn release_painted_surfaces() {
    PLAYLIST_SURFACE.with(|cell| {
        if let Ok(mut held) = cell.try_borrow_mut() {
            *held = None;
        }
    });
    TOOLTIP_POPUP_SURFACE.with(|cell| {
        if let Ok(mut held) = cell.try_borrow_mut() {
            *held = None;
        }
    });
    TOOLTIP_POPUP_PIXELS.with(|cell| {
        if let Ok(mut pixels) = cell.try_borrow_mut() {
            pixels.clear();
            pixels.shrink_to_fit();
        }
    });
}

pub(super) unsafe fn render_layered_preview(hwnd: HWND) {
    // CONTRACT: when `pinned()`, paint the window `pinned_window()` names — the pin's own window,
    // or `PREVIEW_HWND` if it does not stand in one — never the `hwnd` in hand: loop messages carry
    // the hover's window, which an own-window pin has put down. `a_pin` picks the painter below;
    // `GetWindowRect(pinned_window())` gives the place (`the_pin_window_is_down` asks the same window).
    let (window, a_pin) = if pinned() {
        (pinned_window(), true)
    } else {
        (hwnd, false)
    };

    let mut rect = RECT::default();
    if GetWindowRect(window, &mut rect).is_err() {
        return;
    }

    // `a_pin` chooses the painter: a pinned window has its own caption/transport bands and is
    // settled by state, not by window size.
    if a_pin {
        render_pinned_preview_at(window, rect.left, rect.top);
    } else {
        render_layered_preview_at(window, rect.left, rect.top);
    }
}

/// Shrink the hidden preview window to a 1x1 layered box when no pin stands; returns whether it
/// did. Frees the composition surface the display kept for the old size; the next hover paint
/// restores place and size via `render_layered_preview_at` (`UpdateLayeredWindow`).
/// INVARIANT: never while a pin stands — a collapsed pin's hidden window is the box
/// `src/ui/preview_window/requests.rs::preview_window_rect` reads the pin's place from.
/// Called only from `src/ui/preview_window.rs::release_idle_surfaces`, nothing on screen.
pub(super) unsafe fn shrink_the_hidden_preview_window() -> bool {
    if pinned() {
        return false;
    }
    let raw = PREVIEW_HWND.load(Ordering::SeqCst);
    if raw == 0 {
        return false;
    }
    let hwnd = HWND(raw as *mut _);
    if !IsWindow(hwnd).as_bool() || IsWindowVisible(hwnd).as_bool() {
        return false;
    }
    let mut rect = RECT::default();
    if GetWindowRect(hwnd, &mut rect).is_err() {
        return false;
    }
    if rect.right - rect.left <= 1 && rect.bottom - rect.top <= 1 {
        return false;
    }

    // A 1x1 surface is all `UpdateLayeredWindow` reads for a 1x1 box; the caller's
    // `surfaces::release_layered_surfaces` drops it immediately after this returns.
    if ensure_layered_surface(raw, 1, 1).is_none() {
        return false;
    }
    let Some(mem_dc) = layered_surface_dc(raw) else {
        return false;
    };
    let dst_point = POINT {
        x: rect.left,
        y: rect.top,
    };
    let size = SIZE { cx: 1, cy: 1 };
    let src_point = POINT { x: 0, y: 0 };
    let blend = BLENDFUNCTION {
        BlendOp: AC_SRC_OVER as u8,
        BlendFlags: 0,
        SourceConstantAlpha: 255,
        AlphaFormat: AC_SRC_ALPHA as u8,
    };

    UpdateLayeredWindow(
        hwnd,
        None,
        Some(&dst_point),
        Some(&size),
        mem_dc,
        Some(&src_point),
        COLORREF(0),
        Some(&blend),
        ULW_ALPHA,
    )
    .is_ok()
}

/// Paint `CURRENT_MEDIA`'s frame at screen `(x, y)` and size the layered window to it.
///
/// CONTRACT: the window is the frame's size, not the layout's planned box. Every loader draws
/// inside the box it is given (`src/ui/preview_window/load_dispatch.rs::load_media`), so a frame
/// larger than the planned box would hang past the display edge.
///
/// GOTCHA: `UpdateLayeredWindow` applies place, size and surface atomically, so a visible window
/// can take a frame of another size (spinner box -> loaded frame) without the old surface being
/// stretched into the new box: between calls a layered window shows its existing surface at the
/// window's current size.
pub(super) unsafe fn render_layered_preview_at(hwnd: HWND, x: i32, y: i32) {
    let Some((width, height)) = (|| {
        let media_guard = CURRENT_MEDIA.lock().ok()?;
        let media = media_guard.as_ref()?;

        // Not this window's to draw: `MediaType::Video` (mpv/ffplay own window) and engine
        // pages/specimens (`EngineSvg`/`EngineFont`, WebView2 window). `NativeVideo` is drawn here.
        if matches!(
            media.media_type,
            MediaType::Video | MediaType::EngineSvg | MediaType::EngineFont
        ) {
            return None;
        }

        let width = media.current_width();
        let height = media.current_height();
        let expected_size = width as usize * height as usize * 4;
        if width == 0 || height == 0 || media.current_pixels().len() < expected_size {
            return None;
        }

        // `preview_background`: Loading -> Transparent (the spinner frame is just an arc; a
        // backdrop would paint back the square it avoids). Other kinds composite over their
        // kind's backdrop: Image default, Dds, Design or Vector (`Backdrop` in
        // `src/formats/routing.rs`; `src/ui/preview_window/pin_model.rs::preview_background`).
        // Engine kinds never reach here (skipped above).
        let background = preview_background(media.media_type);
        let bits = ensure_layered_surface(hwnd.0 as isize, width, height)?;
        let out = unsafe { std::slice::from_raw_parts_mut(bits, expected_size) };

        // Compose the frame once, then draw the streaming spinner over the result
        // (`OVERLAY_SCRATCH`): only the arc's box (`spinner_overlay_box`) is copied from the
        // source, overlaid, and composited back (`compose_preview_block_into`).
        compose_preview_pixels_into(
            media.current_pixels(),
            width,
            height,
            background,
            media.current_frame_is_opaque(),
            out,
        );

        if media.should_draw_streaming_overlay() {
            let elapsed = media
                .loading_start
                .map(|s| s.elapsed().as_secs_f32())
                .unwrap_or(0.0);
            let angle = elapsed * 2.0 * std::f32::consts::PI * 1.2;

            if let Some(area) = spinner_overlay_box(width, height) {
                OVERLAY_SCRATCH.with(|cell| {
                    let mut box_pixels = cell.borrow_mut();
                    copy_frame_box_into(media.current_pixels(), width, area, &mut box_pixels);
                    overlay_loading_spinner(&mut box_pixels, area, width, height, angle);
                    compose_preview_block_into(&box_pixels, area, background, out, width);
                });
            }
        }

        Some((width, height))
    })() else {
        return;
    };

    let Some(mem_dc) = layered_surface_dc(hwnd.0 as isize) else {
        return;
    };

    let dst_point = POINT { x, y };
    let size = SIZE {
        cx: width as i32,
        cy: height as i32,
    };
    let src_point = POINT { x: 0, y: 0 };
    let blend = BLENDFUNCTION {
        BlendOp: AC_SRC_OVER as u8,
        BlendFlags: 0,
        SourceConstantAlpha: 255,
        AlphaFormat: AC_SRC_ALPHA as u8,
    };

    let _ = UpdateLayeredWindow(
        hwnd,
        None,
        Some(&dst_point),
        Some(&size),
        mem_dc,
        Some(&src_point),
        COLORREF(0),
        Some(&blend),
        ULW_ALPHA,
    );

    // WHY no `publish_pointer_hold` here: per-frame publishing spent extra locks + `GetWindowRect`
    // and defeated the tick's throttle (`POINTER_HOLD_HEARTBEAT_MS`,
    // `src/ui/preview_window/tick.rs`). The tick publishes from a key `(showing, pending_load,
    // pinned, generation, pinned window box)`, so a moved pin or changed frame publishes next
    // tick; at worst the region is one heartbeat behind the paint.
}

/// Whether a pinned film's band needs the pin's own hit-test claim instead of being a transparent
/// hole. True only for `MediaType::Video` (external mpv/ffplay player).
///
/// `Video` has no frame of this app's: the player's window is shown through the film host
/// (`src/ui/preview_window/pin_film_host.rs`) under the pin's layered window. A layered window is
/// hit-tested by pixel alpha, so an alpha-0 band drops the press past the pin instead of dragging
/// it, and hands the pointer to whatever stands behind it (a player may act on it itself, e.g.
/// ffplay's built-in double-click full-screen). The band therefore gets the least coverage a
/// pixel can have — `[1,1,1,1]`, alpha 1/255 (`fill_band_hit_testable`) — invisible to the eye
/// but hit-testable. `Model` is the same hosted-picture case (`a_models_band_is_a_hosts_picture`).
///
/// Chrome rows carry the same claim where they are not the media's own (see
/// `chrome_rows_are_hit_testable`); with overlay chrome they lie inside the band and are covered
/// here.
pub(super) fn film_band_is_hit_testable(media: MediaType) -> bool {
    matches!(media, MediaType::Video)
}

/// Whether a pinned model's band is a host's picture of f3d's window rather than a frame this
/// window draws. True only for `MediaType::Model`.
///
/// A model's picture is another window on every road: f3d renders into its own window, adopted
/// into the hover/pin host and shown through the Shell thumbnail (`f3d_player`). While f3d starts,
/// `load_model_preview` leaves a stand-in frame (uniform BGRA 40) of the future window box;
/// compositing it over the host's picture washes the scene (40/255 grey; an opaque backdrop is
/// replaced outright), because the pin's window is owned by the host and composites over it
/// (`pin_film_host`). The band is therefore answered like a film's: alpha-1 claim where the host
/// is drawing (`fill_band_hit_testable`), opaque black where a host with nothing in it stands
/// (`fill_band_opaque`, `pin_film_host::the_band_is_a_standing_host`).
pub(super) fn a_models_band_is_a_hosts_picture(media: MediaType) -> bool {
    matches!(media, MediaType::Model)
}

/// Whether an engine page's band is the pin's own alpha-1 claim because the pin carries a picture
/// of the page rather than a page the user works in: `media.is_engine() && !runs`.
///
/// An engine page (`EngineSvg`/`EngineFont`) lives in a WebView2 window of its own. When the pin
/// carries it (`!runs`), the engine window is styled `WS_EX_LAYERED` (alpha 1) + `WS_EX_TRANSPARENT`
/// (`src/engines/webview_preview/environment.rs::ex_style_for`) and the pin samples it through the
/// Shell thumbnail (`src/ui/preview_window/pin_page_thumbnail.rs`): a press on the picture is the
/// pin's, so the band gets the alpha-1 claim (`fill_band_hit_testable`, `[1,1,1,1]`).
/// INVARIANT: a running page (`runs`) is clicked into directly; its band must stay alpha 0, or
/// links/selection/wheel never reach the page.
///
/// Asked of the page, not the kind: SVG, HTML and font specimens all arrive as `EngineSvg` or
/// `EngineFont` (`src/ui/preview_window/media_data.rs::pinned_engine_media`).
pub(super) fn a_pages_band_is_hit_testable(media: MediaType, runs: bool) -> bool {
    media.is_engine() && !runs
}

/// Whether a PDF's Chromium viewer window is up for this pin: `MediaType::Pdf` and
/// `crate::engines::pdf_viewer::is_up_for(owner)` (viewer live for this owner, Shown or suspended).
///
/// The band is still the document's when false (`the_document_holds_the_band`): a viewer that
/// never came up leaves the margin frame, never a page raster (`a_documents_media` is a 1x1
/// placeholder). Caller: `src/ui/preview_window/pin_chrome_layout.rs::pin_ask_keyboard_back`
/// (`pdf_autofocus` on: do not take the keyboard back from a revealed viewer).
pub(super) fn a_documents_band_is_the_viewers(media: MediaType, owner: isize) -> bool {
    media == MediaType::Pdf && crate::engines::pdf_viewer::is_up_for(owner)
}

/// Whether a pinned PDF's band belongs to the document on every road this window draws it: true
/// for `MediaType::Pdf` while `src/ui/preview_window/pin_lifecycle.rs::the_pinned_document_is_full`
/// (the pin's `Preview Settings → Document → Pin Mode → Full Mode` row). `owner` is ignored.
///
/// WHY the row and not a viewer: Full Mode hands every pinned document to Chromium before the
/// browser arrives. Waiting for the viewer would paint a page-one raster where the document is
/// about to be (the old two-load flicker), and a pinned document's media is now the kind alone
/// (`src/ui/preview_window/media_data.rs::a_documents_media`, a 1x1 placeholder — no raster).
/// Row off (Preview Mode): the single page this app draws itself.
///
/// The viewer's state is deliberately not asked: a viewer that fails leaves the band still the
/// document's — the margin frame (`render_pinned_preview_at`), never a raster.
pub(super) fn the_document_holds_the_band(media: MediaType, owner: isize) -> bool {
    let _ = owner;
    media == MediaType::Pdf && the_pinned_document_is_full()
}

/// Whether the chrome's own rows of a pinned window need the pin's alpha-1 claim painted here:
/// `!overlay` (chrome in bands around the media).
///
/// The strips carry the chrome on every road and take no input, so the pin's layered surface owes
/// those rows the least hit-testable pixel `[1,1,1,1]` (alpha 1/255, `fill_band_hit_testable`) —
/// same claim and reason as the film band (`pin_chrome_strips`). Overlay kinds (`true`) have no
/// such rows: chrome lies inside the media band, already covered by the media, its cover, or the
/// film claim plus `claim_the_holes`.
pub(super) fn chrome_rows_are_hit_testable(overlay: bool) -> bool {
    !overlay
}

/// Paint a pinned window: media band content plus chrome/overlays (caption, transport bar,
/// playlist band, popups, tooltip) into a layered surface of `width x (height + slack)`; returns
/// whether `UpdateLayeredWindow` accepted it.
///
/// CONTRACT: like `render_layered_preview_at`, but the frame lands at `band_top` inside the window
/// (`pinned_band_rows`: whole window for overlay chrome, else between caption/transport/playlist
/// bands). The bitmap carries no chrome pixels: strips paint from `CHROME_SURFACE`/
/// `TRANSPORT_SURFACE` and this surface only holds the pin's claim on those rows
/// (`chrome_rows_are_hit_testable`, `pin_chrome_strips`). Resize slack rows stay transparent
/// (`the_slack_a_resize_paints_with`).
///
/// Band roads when this window does not compose a frame:
/// - pin-carried engine page: alpha-1 claim (`fill_band_hit_testable`); picture is the Shell thumbnail.
/// - running engine page: left alpha 0 so the WebView2 window keeps the band's clicks.
/// - `Pdf` in Full Mode (`the_document_holds_the_band`): whole band opaque in `palette.background`
///   (alpha-1 if no palette); Chromium's viewer sits inset by `PIN_DOCUMENT_MARGIN_PIXELS`.
/// - `Video`/`Model` (`film_band_is_hit_testable`, `a_models_band_is_a_hosts_picture`): opaque black
///   where a host with nothing in it stands or a film has no host; else alpha-1 claim.
/// - every other kind: composed into the band (`compose_media_into_band`), with `fill_band_backdrop`
///   outside the picture box when zoomed.
pub(super) unsafe fn render_pinned_preview_at(hwnd: HWND, x: i32, y: i32) -> bool {
    // Optional resize-probe clock; `Some` only while an `RHP_RESIZE_TRACE` step is open
    // (`src/ui/preview_window/pin_resize_probe.rs::a_step_started`).
    let started = pin_resize_probe::a_step_started();
    // Clear the pan-repaint latch up front: this paint draws the pan the pin holds. The road that
    // finds no pin would otherwise leave `A_PAN_OWES_A_REPAINT` standing forever, making the loop
    // repaint every tick (`src/ui/preview_window/pin_geometry.rs::A_PAN_OWES_A_REPAINT`). No
    // message can move the pan before the compose below (same-thread message pump).
    the_pan_was_drawn();
    let Some(paint) = pinned_paint() else {
        return false;
    };

    let (width, height) = (paint.width, paint.height);
    let caption_height = paint.caption_height;
    let (padding, slack) =
        the_slack_a_resize_paints_with(a_resize_asks_the_surface_for_a_row_of_slack(
            paint.resizing,
            pin_film_host::film_host().is_some(),
        ));
    let rows = height + slack;
    let Some(bits) = ensure_layered_surface(hwnd.0 as isize, width as u32, rows as u32) else {
        return false;
    };
    let stride = width as usize * 4;
    let whole = std::slice::from_raw_parts_mut(bits, stride * rows as usize);
    whole.fill(0);
    // The pin's own rows: `out` begins at `padding`; the rest of `whole` is resize slack, left
    // transparent (`the_slack_a_resize_paints_with`).
    let out = &mut whole[padding as usize * stride..(padding as usize + height as usize) * stride];

    // Chrome palette, read once; its `background` is also the Full Mode document band's frame
    // colour. `None` unless a caption or transport bar is drawn (the document band then falls back
    // to the alpha-1 claim).
    let palette = if paint.caption || (paint.transport_height > 0 && paint.bar) {
        pin_chrome::ChromePalette::current()
    } else {
        None
    };

    // `pinned_band_rows`: overlay kinds draw media the whole window down; others between the
    // caption, transport and playlist bands. `compose_media_into_band` composes row-for-row when
    // source == band size, copies when opaque and source == frame size, else resamples (a resize
    // under the hand samples the media at the dragged size, not its old frame size).
    let (band_top, band_height) = pinned_band_rows(
        height,
        caption_height,
        paint.transport_height,
        paint.overlay,
        paint.playlist,
    );
    let band_height = band_height.max(1) as u32;
    let band_width = width.max(1) as u32;
    let mem_dc = layered_surface_dc(hwnd.0 as isize);

    // Media box inside the band (`PinZoom::picture_box`): the whole band unless the wheel has
    // zoomed the picture larger than a window that stopped growing; the box may exceed the band and
    // is carried around inside it (clipped at the surface edges).
    // GOTCHA: `picture_box` returns `(left, top, right, bottom)` while `BandTarget::frame` and
    // `fill_band_backdrop` take `(left, top, width, height)`; convert edges to extents here.
    //
    // `exact` is the same place in the zoom's own floats (`PinZoom::picture_place`): the sampler
    // maps through it, not `frame`, so sub-pixel motion does not step on the pixel grid.
    let (frame, exact) = match paint.zoom {
        Some(zoom) => {
            let (left, top, right, bottom) =
                zoom.picture_box((band_width as i32, band_height as i32));

            (
                (left, top, right - left, bottom - top),
                zoom.picture_place((band_width as i32, band_height as i32)),
            )
        }
        None => (
            (0, 0, band_width as i32, band_height as i32),
            (0.0, 0.0, band_width as f32, band_height as f32),
        ),
    };

    // True when the picture box differs from the whole band; only then is `fill_band_backdrop` run.
    let zoomed = frame != (0, 0, band_width as i32, band_height as i32);

    // Whether this window composes the media into the band itself. False when there is no layered
    // DC or media, or the kind is engine-drawn, `Video`, a Full Mode document band, or `Model`.
    // Non-composed branches fill the whole band themselves (claim, frame colour or black), except
    // a running engine page, which stays alpha 0 on purpose.
    let composed_here = mem_dc.is_some()
        && CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| {
                media.as_ref().map(|media| {
                    !media.media_type.is_engine()
                        && !matches!(media.media_type, MediaType::Video)
                        // Full Mode PDF: the band belongs to the document (`the_document_holds_the_band`);
                        // composing a raster/placeholder here would paint under the viewer's band.
                        && !the_document_holds_the_band(media.media_type, hwnd.0 as isize)
                        // Model: f3d's picture is shown through the host; composing the stand-in
                        // frame would paint it over the scene (`a_models_band_is_a_hosts_picture`).
                        && !a_models_band_is_a_hosts_picture(media.media_type)
                })
            })
            .unwrap_or(false);

    // Zoomed picture: fill the band outside `frame` with its backdrop before composing. A
    // transparent strip where the picture used to be is click-through (layered hit test follows
    // pixel alpha; `fill_band_backdrop`). Filling only the uncovered rows/columns costs nothing
    // measurable; filling the whole band first measured 2.0 ms of a 144 Hz frame's 6.94 ms budget.
    if zoomed && mem_dc.is_some() {
        // `pinned_band_backdrop`: Zoom Background (`zoom_background`) when zoomed && opaque, else
        // the file kind's backdrop (`preview_background`) — same background the compose below
        // uses. No media in hand yet -> `zoom_background()`.
        let backdrop = CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| {
                media.as_ref().map(|media| {
                    pinned_band_backdrop(media.media_type, true, media.current_frame_is_opaque())
                })
            })
            .unwrap_or_else(zoom_background);

        fill_band_backdrop(
            out,
            band_width,
            band_top.max(0) as u32,
            band_height,
            if composed_here {
                frame
            } else {
                (0, 0, band_width as i32, band_height as i32)
            },
            backdrop,
        );
    }

    if mem_dc.is_some() {
        if let Ok(media) = CURRENT_MEDIA.lock() {
            if let Some(media) = media.as_ref() {
                if composed_here {
                    // Same rule as the zoom fill: Zoom Background when zoomed && opaque, else the
                    // file kind's backdrop (`pinned_band_backdrop`).
                    let backdrop = pinned_band_backdrop(
                        media.media_type,
                        zoomed,
                        media.current_frame_is_opaque(),
                    );

                    compose_media_into_band(
                        media.current_pixels(),
                        media.current_width(),
                        media.current_height(),
                        (band_width, band_height),
                        backdrop,
                        media.current_frame_is_opaque(),
                        BandTarget {
                            out,
                            width: band_width,
                            origin_y: band_top.max(0) as u32,
                            height: band_height,
                            frame,
                            // Sub-pixel place the picture really lands at (`PinZoom::picture_place`),
                            // not the rounded box; the sampler maps through it so a moving zoom does
                            // not step on the pixel grid (`BandTarget::exact`).
                            exact,
                        },
                    );
                } else if a_pages_band_is_hit_testable(
                    media.media_type,
                    webview_preview::the_shown_page_runs(),
                ) {
                    // Pin-carried engine page: only the alpha-1 claim is drawn here; the picture
                    // itself is the Shell's thumbnail of the page (`a_pages_band_is_hit_testable`).
                    fill_band_hit_testable(out, band_width, band_top.max(0) as u32, band_height);
                } else if the_document_holds_the_band(media.media_type, hwnd.0 as isize) {
                    // Full Mode PDF band: Chromium's viewer covers the middle inset by
                    // `PIN_DOCUMENT_MARGIN_PIXELS`; the margin rows/columns are this app's frame,
                    // filled opaque in `palette.background` (caption colour). A transparent margin
                    // would drop presses through and read as a hole between caption and document.
                    // Fill the whole band, not just the frame: the viewer's window composites over
                    // it, and one fill is cheaper than four frame spans.
                    match palette.as_ref().map(|palette| palette.background) {
                        Some(background) => fill_band_opaque_with(
                            out,
                            band_width,
                            band_top.max(0) as u32,
                            band_height,
                            background,
                        ),
                        // No palette (no theme/caption/bar): still owe the band a hit-test claim.
                        None => fill_band_hit_testable(
                            out,
                            band_width,
                            band_top.max(0) as u32,
                            band_height,
                        ),
                    }
                } else if film_band_is_hit_testable(media.media_type)
                    || a_models_band_is_a_hosts_picture(media.media_type)
                {
                    // Hosted picture (`Video` film or `Model`): this window has no frame of its own
                    // to compose; the band is only the pin's coverage claim or black. A `Model`'s
                    // stand-in frame is never painted over the host (`a_models_band_is_a_hosts_picture`).
                    // CONTRACT:
                    // - Opaque black (`fill_band_opaque`) when `the_band_is_a_standing_host()`
                    //   (host holds the band and is either hidden, or has no cover and is not
                    //   drawing), or for a film with no host at all (`the_band_has_no_host`, take-up
                    //   before the hover host is promoted) — a hole there would show the desktop.
                    // - Otherwise alpha-1 claim (`fill_band_hit_testable`): the app's cover stands in
                    //   the host (`the_cover_stands`), or the host is already drawing a picture of
                    //   any player's (`the_host_is_drawing`, outgoing film while the next is adopted).
                    // WHY: black over the cover or an outgoing picture paints them out (~70 ms after
                    // a seek the band flips lit -> black); a hole over a hidden/empty host exposes
                    // the desktop or leaves a black rectangle after `take_the_film_off_the_band`.
                    let a_film_stands_in_the_band = pin_film_host::the_band_is_a_standing_host()
                        || (film_band_is_hit_testable(media.media_type)
                            && pin_film_host::the_band_has_no_host());
                    if a_film_stands_in_the_band {
                        match pin_film_host::film_host() {
                            Some(host) => note_pin_trace!(
                                "pin band filled black: host {:?} drawing 0 cover 0",
                                host,
                            ),
                            None => note_pin_trace!("pin band filled black: no host"),
                        }
                        fill_band_opaque(out, band_width, band_top.max(0) as u32, band_height);
                    } else {
                        if pin_film_host::film_host().is_none() {
                            note_pin_trace!("pin band left a hole: no host");
                        }
                        fill_band_hit_testable(
                            out,
                            band_width,
                            band_top.max(0) as u32,
                            band_height,
                        );
                    }
                }
            }
        }
    }

    // Loading arc, drawn over the band and under the chrome (no-op unless `pin_arc_angle()` is
    // `Some`; `src/ui/preview_window/loading_paint.rs::paint_pin_spinner`). Skipped over:
    // - a film (`Video` or `NativeVideo`): the band is a moving picture, and an arc over it reads
    //   as a stuck spinner (`the_band_shows_a_film`).
    // - a document band (`the_document_holds_the_band`): Chromium's viewer covers the middle of
    //   the band; the wait is shown in `Caption::loading` instead.
    if !the_band_shows_a_film()
        && !current_media_type()
            .is_some_and(|kind| the_document_holds_the_band(kind, hwnd.0 as isize))
    {
        paint_pin_spinner(out, width.max(1) as u32, band_top, band_height as i32);
    }

    // Page caret, drawn over the composed frame instead of into it: the blink toggles lit/dark
    // (~2 repaints/s), and redrawing the text frame for each phase would restyle a screenful of
    // text for a 1-px bar (`text_caret::caret_mark`, `pin_chrome::paint_text_caret`).
    paint_pin_caret(out, width, band_top, &paint);

    // Find bar card over a pinned text page, drawn into the band's pixels (text pages host no
    // window, unlike the volume popup's strip road; `src/ui/preview_window/text_find.rs::find_bar`).
    paint_pin_find_bar(out, width, &paint);

    // Playlist band below a pinned sound's card (pin's own rows, not media's): painted opaque so
    // presses hit the pin, not the listing behind (`pin_playlist::paint_the_band`).
    if paint.playlist > 0 {
        PLAYLIST_SURFACE.with(|cell| {
            let mut surface = cell.borrow_mut();
            let wanted = (width.max(1) as u32, paint.playlist.max(1) as u32);
            if surface
                .as_ref()
                .map(|surface| (surface.width, surface.height))
                != Some(wanted)
            {
                *surface = DibSurface::create(wanted.0, wanted.1);
            }
            if let Some(surface) = surface.as_ref() {
                pin_playlist::paint_the_band(out, surface, stride, width, height, &paint);
            }
        });
    }

    // Chrome for the strips: each strip is painted whole or not at all, and caption/bar are asked
    // independently (`PinChrome`). The bitmap never carries chrome pixels: strips composite their
    // surfaces over the claim rows (`chrome_rows_are_hit_testable`, `pin_chrome_strips`).
    // Caption strip (window's first rows):
    if paint.caption {
        if let Some(palette) = palette.as_ref() {
            let caption = pin_chrome::Caption {
                title: &paint.title,
                detail: &paint.detail,
                maximized: paint.maximized,
                read_only: paint.read_only,
                maximizable: paint.maximizable,
                detachable: paint.detachable,
                always_on_top: paint.always_on_top,
                full_mode: paint.full_mode,
                hovered: paint.hovered,
                pressed: paint.pressed,
                // Wait arc beside the name (`pin_arc_angle`); the only visible wait while
                // Chromium's viewer covers the band.
                loading: paint.loading,
            };

            CHROME_SURFACE.with(|cell| {
                let mut surface = cell.borrow_mut();
                let wanted = (width.max(1) as u32, caption_height.max(1) as u32);
                if surface
                    .as_ref()
                    .map(|surface| (surface.width, surface.height))
                    != Some(wanted)
                {
                    *surface = DibSurface::create(wanted.0, wanted.1);
                }
                if let Some(surface) = surface.as_ref() {
                    pin_chrome::paint_caption(surface, palette, &caption, paint.dpi);
                }
            });
        }
    }

    // Hit-test claim for chrome rows outside the media band (`chrome_rows_are_hit_testable`).
    // Non-overlay kinds (`!overlay`): fill caption/transport rows with the alpha-1 claim even when
    // the strip itself is hidden. Overlay kinds keep the band's own claim and only top up alpha-0
    // holes under a strip that is actually drawn (`claim_the_holes`). A layered window is
    // hit-tested by pixel alpha, so these rows must not be see-through (`fill_band_hit_testable`).
    if chrome_rows_are_hit_testable(paint.overlay) {
        if caption_height > 0 {
            fill_band_hit_testable(out, width.max(1) as u32, 0, caption_height.max(1) as u32);
        }
        if paint.transport_height > 0 {
            fill_band_hit_testable(
                out,
                width.max(1) as u32,
                (height - paint.transport_height).max(0) as u32,
                paint.transport_height.max(1) as u32,
            );
        }
    } else {
        // Overlay kinds: a composited band already carries its own claim; only the rows a drawn
        // strip stands over are topped up where the band left alpha 0 (e.g. no media between two
        // files). `claim_the_holes` rewrites only alpha-0 pixels.
        if caption_height > 0 && paint.caption {
            claim_the_holes(out, width.max(1) as u32, 0, caption_height.max(1) as u32);
        }
        if paint.transport_height > 0 && paint.bar {
            claim_the_holes(
                out,
                width.max(1) as u32,
                (height - paint.transport_height).max(0) as u32,
                paint.transport_height.max(1) as u32,
            );
        }
    }

    // Transport bar for kinds with a transport strip, painted into `TRANSPORT_SURFACE` for the
    // strips (never into the bitmap), same as the caption.
    if paint.transport_height > 0 && paint.bar {
        if let Some(palette) = palette.as_ref() {
            let state = pin_chrome::TransportState {
                interactive: paint.transport_live,
                playing: paint.playing,
                // Played picture: seconds at the dragged share (`pin_frame_playhead`), else the
                // current frame's timeline position; other kinds: drag aim or `pin_playhead`.
                position: paint.position,
                duration: paint.duration,
                hovered: paint.transport.hovered,
                pressed: paint.transport.pressed,
                volume: paint.volume.level,
                volume_open: paint.volume.open,
                animated: paint.transport_animated,
                controllable: paint.transport_controllable,
                // FPS popup open: the FPS button stays pressed-washed (`TransportState::fps_open`).
                fps_open: paint.fps.open,
                // `(1-based frame, total frames)` under a drag, drawn over the track start
                // (`src/text/pin_chrome/transport.rs::paint_frame_count`).
                frames: paint.frames,
            };

            TRANSPORT_SURFACE.with(|cell| {
                let mut surface = cell.borrow_mut();
                let wanted = (width.max(1) as u32, paint.transport_height.max(1) as u32);
                if surface
                    .as_ref()
                    .map(|surface| (surface.width, surface.height))
                    != Some(wanted)
                {
                    *surface = DibSurface::create(wanted.0, wanted.1);
                }
                if let Some(surface) = surface.as_ref() {
                    pin_chrome::paint_transport(surface, palette, &state, paint.dpi);
                }
            });
        }
    }

    // Volume popup, over the media above its button. Drawn here, before the FPS popup and the
    // tooltip. The button source is asked of the pin (`pinned_volume_geometry` ->
    // `pinned_volume_panel`): transport strip button for a film, card button for a sound, both
    // opening `pin_chrome::VolumePopup`.
    if let (true, Some(popup)) = (paint.volume.open, paint.volume_popup.as_ref()) {
        if let Some(palette) = pin_chrome::ChromePalette::current() {
            pin_chrome::paint_volume_popup(
                out,
                width,
                &palette,
                popup,
                paint.volume.level,
                paint.volume.dragging,
            );

            // Also copy into `VOLUME_SURFACE`, shifted to the strip's own corner (popup footprint
            // only): the volume strip carries the popup over a hosted film's picture
            // (`pin_chrome_strips`). Clear first: `paint_volume_popup` blends onto transparency.
            let bounds = pin_chrome::volume_popup_bounds(popup, width, height);
            let wanted = (
                (bounds.right - bounds.left).max(0) as u32,
                (bounds.bottom - bounds.top).max(0) as u32,
            );
            if wanted.0 > 0 && wanted.1 > 0 {
                let shifted = pin_chrome::VolumePopup {
                    panel: RECT {
                        left: popup.panel.left - bounds.left,
                        top: popup.panel.top - bounds.top,
                        right: popup.panel.right - bounds.left,
                        bottom: popup.panel.bottom - bounds.top,
                    },
                    track: RECT {
                        left: popup.track.left - bounds.left,
                        top: popup.track.top - bounds.top,
                        right: popup.track.right - bounds.left,
                        bottom: popup.track.bottom - bounds.top,
                    },
                };

                VOLUME_SURFACE.with(|cell| {
                    let mut surface = cell.borrow_mut();
                    if surface
                        .as_ref()
                        .map(|surface| (surface.width, surface.height))
                        != Some(wanted)
                    {
                        *surface = DibSurface::create(wanted.0, wanted.1);
                    }
                    if let Some(surface) = surface.as_ref() {
                        let stride = wanted.0 as usize * 4;
                        let bits = surface.bits();
                        let whole =
                            std::slice::from_raw_parts_mut(bits, stride * wanted.1 as usize);
                        whole.fill(0);
                        pin_chrome::paint_volume_popup(
                            whole,
                            wanted.0 as i32,
                            &palette,
                            &shifted,
                            paint.volume.level,
                            paint.volume.dragging,
                        );
                    }
                });
            }
        }
    }

    // FPS popup for a played picture: same panel/groove shape as the volume popup, a knob at
    // `PinFps::pace()` and the pace number painted over it (`pin_chrome::paint_fps_popup`,
    // `pin_chrome::paint_fps_popup_text`; `PinFps` in `src/ui/preview_window/pin_model.rs`).
    if let (true, Some(popup)) = (paint.fps.open, paint.fps_popup.as_ref()) {
        if let Some(palette) = pin_chrome::ChromePalette::current() {
            let bounds = pin_chrome::volume_popup_bounds(popup, width, height);
            let wanted = (
                (bounds.right - bounds.left).max(0) as u32,
                (bounds.bottom - bounds.top).max(0) as u32,
            );
            if wanted.0 > 0 && wanted.1 > 0 {
                let shifted = pin_chrome::VolumePopup {
                    panel: RECT {
                        left: popup.panel.left - bounds.left,
                        top: popup.panel.top - bounds.top,
                        right: popup.panel.right - bounds.left,
                        bottom: popup.panel.bottom - bounds.top,
                    },
                    track: RECT {
                        left: popup.track.left - bounds.left,
                        top: popup.track.top - bounds.top,
                        right: popup.track.right - bounds.left,
                        bottom: popup.track.bottom - bounds.top,
                    },
                };

                FPS_SURFACE.with(|cell| {
                    let mut surface = cell.borrow_mut();
                    if surface
                        .as_ref()
                        .map(|surface| (surface.width, surface.height))
                        != Some(wanted)
                    {
                        *surface = DibSurface::create(wanted.0, wanted.1);
                    }
                    let Some(surface) = surface.as_ref() else {
                        return;
                    };

                    let stride = wanted.0 as usize * 4;
                    let bits = surface.bits();
                    let whole = std::slice::from_raw_parts_mut(bits, stride * wanted.1 as usize);
                    whole.fill(0);
                    pin_chrome::paint_fps_popup(
                        whole,
                        wanted.0 as i32,
                        &palette,
                        &shifted,
                        paint.fps.pace(),
                        current_animated_fps_max(),
                        paint.fps.dragging,
                    );

                    // Pace number drawn over the groove in the strip's GDI text; the panel/groove/
                    // slider above comes from `paint_fps_popup` (`pin_chrome::paint_fps_popup_text`).
                    pin_chrome::paint_fps_popup_text(
                        surface,
                        &palette,
                        &shifted,
                        paint.fps.pace(),
                        paint.dpi,
                    );
                });
            }
        }
    }

    // Caption tooltip. In-surface fallback sits below the caption strip over the media so it does
    // not cover the buttons it describes (`pin_chrome::tooltip_layout`); text-run tooltips and
    // any tooltip over a document viewer go through the popup road
    // (`paint_pin_tooltip_in_a_popup`). Drawn last, above all popups.
    paint_pin_tooltip(hwnd, out, width, height, &paint, caption_height);

    // Window place: one row higher per row the picture was pushed down (`padding`), so the
    // picture lands exactly on the pin box `(x, y)`.
    let place = (x, y - padding);
    let dst_point = POINT {
        x: place.0,
        y: place.1,
    };
    let size = SIZE {
        cx: width,
        cy: rows,
    };
    let src_point = POINT { x: 0, y: 0 };
    let blend = BLENDFUNCTION {
        BlendOp: AC_SRC_OVER as u8,
        BlendFlags: 0,
        SourceConstantAlpha: 255,
        AlphaFormat: AC_SRC_ALPHA as u8,
    };

    // `true` iff `UpdateLayeredWindow` accepted the surface. Callers about to show the window need
    // it: a shown layered window with no surface is the desktop through an empty frame
    // (`show_pinned_window`, `the_pin_owes_a_paint`).
    let painted = match layered_surface_dc(hwnd.0 as isize) {
        Some(mem_dc) => UpdateLayeredWindow(
            hwnd,
            None,
            Some(&dst_point),
            Some(&size),
            mem_dc,
            Some(&src_point),
            COLORREF(0),
            Some(&blend),
            ULW_ALPHA,
        )
        .is_ok(),
        None => false,
    };

    // Sync the chrome strips with the surfaces painted above (`pin_chrome_strips`): this paint is
    // where the chrome's show/hide is answered, so it also carries the fresh pixels to the strips.
    pin_chrome_strips::sync_the_chrome_strips();
    PIN_PAINTS.fetch_add(1, Ordering::Relaxed);
    pin_resize_probe::note_the_paint(started);
    painted

    // Same as `render_layered_preview_at`: the tick publishes the pointer hold
    // (`POINTER_HOLD_HEARTBEAT_MS`), not this paint.
}

/// Pinned-window paint counter: incremented at the end of `render_pinned_preview_at` after
/// `UpdateLayeredWindow` and `pin_chrome_strips::sync_the_chrome_strips` (also when `painted` is
/// `false`). Watched by `src/ui/preview_window/tick.rs::the_pin_owes_a_paint` and the caret-lag
/// probe `src/ui/preview_window/tests/probes.rs::pin_text_caret_lag_probe`.
pub(super) static PIN_PAINTS: AtomicU64 = AtomicU64::new(0);

/// Whether a resize paint asks `the_slack_a_resize_paints_with` for its slack row:
/// `resizing && !a_film_host_stands`.
///
/// A film-host pin asks for none: the picture is another window the Shell composes, so the row the
/// slack moves the pin's window by would be the band moving while the film stayed — jitter on
/// every paint. Pins with no host draw this app's own pixels and take the slack that clears the
/// shrink ghost (`the_slack_a_resize_paints_with`).
pub(super) fn a_resize_asks_the_surface_for_a_row_of_slack(
    resizing: bool,
    a_film_host_stands: bool,
) -> bool {
    resizing && !a_film_host_stands
}

/// Resize slack `(padding, slack_rows)`: `slack_rows` is how many extra rows the surface has beyond
/// the pin's own rows (1 while resizing, else 0); `padding` is the row the picture is pushed down
/// into them, alternating 1,0 on successive resize paints.
///
/// WHY: the shrink ghost. A window resized from its right/bottom edge (size changes, place does
/// not) leaves a frozen copy of itself in the desktop strip it gives up; a window that also moves
/// makes the desktop redraw that strip. Each resize paint therefore alternates the picture between
/// surface rows 0 and 1 and moves the window up by the same row: the window changes place by one
/// pixel per paint while the picture still lands exactly on the pin's box `(x, y)`.
/// Rejected: moving the window alone — the picture is visibly a pixel off while the drag shrinks,
/// and a hand that jitters a pixel makes the picture shiver.
///
/// INVARIANT: `padding` and `slack_rows` come as a pair; when `resizing` is false both are 0 and
/// `THE_ROW_A_RESIZE_PAINTS_THE_PICTURE_DOWN` is reset to 0 (last paint puts the window back on
/// its box). The extra row stays transparent (`render_pinned_preview_at` clears `whole`).
pub(super) fn the_slack_a_resize_paints_with(resizing: bool) -> (i32, i32) {
    /// Which side of the slack the picture stood on last, so that the next paint of the drag stands
    /// it on the other one.
    static STANDING_ON: Lazy<Mutex<bool>> = Lazy::new(|| Mutex::new(false));

    if !resizing {
        THE_ROW_A_RESIZE_PAINTS_THE_PICTURE_DOWN.store(0, Ordering::SeqCst);
        return (0, 0);
    }

    let Ok(mut on) = STANDING_ON.lock() else {
        THE_ROW_A_RESIZE_PAINTS_THE_PICTURE_DOWN.store(0, Ordering::SeqCst);
        return (0, 0);
    };
    *on = !*on;

    let chosen = if *on { (1, 1) } else { (0, 1) };
    THE_ROW_A_RESIZE_PAINTS_THE_PICTURE_DOWN.store(chosen.0, Ordering::SeqCst);
    chosen
}

/// Row the last resize paint pushed the pin's picture down by (= row the window was placed higher);
/// read by children of the pin window so they stay on the band.
///
/// The chrome strips (`pin_chrome_strips::place_the_chrome_strips`) are placed in the pin's client
/// coordinates and ride every window move: without adding this row back they would bob by a pixel
/// on every resize paint while the window moves for slack. A film host is not a child — it is
/// placed independently at the band, so moving the pin does not move it.
///
/// Returns 0 unless a resize drag is in flight (`PinDragAction::Resize`), so a release or lost
/// capture that never repaints cannot leave a stale row over children whose window stopped moving.
/// Cost: on the single paint at a drag's end the window is still a row up while this answer is 0.
static THE_ROW_A_RESIZE_PAINTS_THE_PICTURE_DOWN: AtomicI32 = AtomicI32::new(0);

pub(super) fn the_row_a_resize_paints_the_picture_down() -> i32 {
    let resizing = pin_state()
        .and_then(|pinned| {
            pinned
                .pin()
                .and_then(|pin| pin.dragging.map(|drag| drag.action))
        })
        .is_some_and(|action| matches!(action, PinDragAction::Resize(_)));

    if !resizing {
        return 0;
    }

    THE_ROW_A_RESIZE_PAINTS_THE_PICTURE_DOWN.load(Ordering::SeqCst)
}

/// Snapshot of everything one pinned-window repaint needs: size, bands, chrome state, caption text
/// and tooltip.
///
/// Owned value, not a borrow: the `pin_state` guard is dropped before media/player queries and
/// before any paint (see `pinned_paint`); re-locking it there deadlocks, and the pointer-hold
/// publish (`publish_pointer_hold`) takes the same lock.
pub(super) struct PinnedPaint {
    pub(super) width: i32,
    pub(super) height: i32,
    /// Whether a resize drag is in flight (`PinDragAction::Resize`); with no film host it is what
    /// asks the surface for a slack row (`a_resize_asks_the_surface_for_a_row_of_slack`).
    pub(super) resizing: bool,
    pub(super) caption_height: i32,
    pub(super) transport_height: i32,
    /// Playlist band rows below a pinned sound's card; 0 for other kinds and when the band is down
    /// (`pin_playlist::playlist_rows`).
    pub(super) playlist: i32,
    /// How the media is placed inside its band; `None` for kinds the wheel does not zoom, which
    /// draw the band whole. A zoomed picture can be larger than the band and panned
    /// (`PinZoom::picture_box`, `PinZoom::picture_place`).
    pub(super) zoom: Option<PinZoom>,
    /// Chrome drawn over the media (`true`) vs in bands around it (`false`): selects
    /// `pinned_band_rows` (whole window vs between caption/transport/playlist) and the claim road.
    pub(super) overlay: bool,
    /// Whether the caption / transport strip is drawn this frame: each strip is whole or absent,
    /// asked independently (`PinChrome`; caption also needs `pin.caption > 0` and `caption_fits`).
    pub(super) caption: bool,
    pub(super) bar: bool,
    pub(super) dpi: u32,
    pub(super) title: String,
    /// Caption facts after the file name, formatted for `Information → Verbosity → Pin Mode`
    /// (`src/ui/preview_window/pin_info.rs::PinInfo::detail_in`); empty for `Filename Only` and
    /// files with nothing extra to say.
    pub(super) detail: String,
    /// Caption loading-arc angle; `Some` while waiting for a file. UNIT: radians, 1.2 rev/s
    /// (`src/ui/preview_window/loading_paint.rs::pin_arc_angle`).
    pub(super) loading: Option<f32>,
    /// Whether the caption draws the `Read only` pill: true iff `CURRENT_MEDIA.text_state` is
    /// `Some` (pinned text page or archive listing, `pinned_read_only`). Captured in this snapshot
    /// so caption paint and press geometry (`pin_input.rs::pinned_caption_text_layout`) share it.
    pub(super) read_only: bool,
    pub(super) maximized: bool,
    /// Whether the caption offers Maximize (`pin.frame != PinFrame::None`; see
    /// `src/ui/preview_window/pin_geometry.rs::PinFrame`).
    pub(super) maximizable: bool,
    /// Whether the caption's Detach button is live: `false` in a detached window
    /// (`src/app/detach.rs::is_detached`); the button stays drawn as a spent state and accepts no
    /// press (`pin_chrome::Caption::detachable`).
    pub(super) detachable: bool,
    pub(super) always_on_top: bool,
    /// Caption Full Mode button state: `Some(true)` = full mode, `Some(false)` = normal mode,
    /// `None` = kind has no Full Mode toggle (`full_mode_button_offered`,
    /// `the_pinned_document_is_full`).
    pub(super) full_mode: Option<bool>,
    /// Whether this pin is a PDF in Full Mode (`MediaType::Pdf` + `the_pinned_document_is_full`), where
    /// Chromium's viewer window stands over the pin's band below the caption; the caption tooltip
    /// cannot be drawn in the pin's surface there, so it is carried in its own popup: above the
    /// anchor, or beside it when the work area has no room above (`paint_pin_tooltip_in_a_popup`).
    pub(super) document_viewer: bool,
    pub(super) hovered: Option<pin_chrome::CaptionButton>,
    pub(super) pressed: Option<pin_chrome::CaptionButton>,
    /// Tooltip the caption is showing, if any: a caption button's name or the whole wording of a
    /// Filename/Detail run; `None` when no tooltip is due or its text is empty
    /// (`PinTooltip::shown`, `PinTooltip::text_shown`, `PinTooltip::text_for`,
    /// `pin_chrome::caption_tooltip_text`).
    ///
    /// Owned, not borrowed: `pin_state` is released before drawing, so the text is copied out
    /// under the lock (`PinTooltip::text_for` in `pin_model.rs`).
    pub(super) tooltip: Option<PinTooltipPaint>,
    pub(super) transport: PinTransport,
    /// Pin-local playback level and popup state (see `PinVolume` in `pin_chrome_layout.rs`).
    pub(super) volume: PinVolume,
    /// Volume panel geometry while `volume.open`, else `None`; asked of the pin rather than
    /// recomputed at paint so the panel drawn is the panel press/drag hit-tests use
    /// (`pinned_volume_geometry`).
    pub(super) volume_popup: Option<pin_chrome::VolumePopup>,
    /// Find bar placement while a pinned text page's bar is open, else `None` (also `None` for
    /// non-text media); asked like `volume_popup` so the card painted is the card presses hit
    /// (`text_find::find_bar`).
    pub(super) find_bar: Option<text_find::FindBarPlacement>,
    /// Feeds `TransportState::interactive`: `true` for drivable players (`Video`, `NativeVideo`,
    /// engine or external); `false` for played-picture bars whose controls are app-local
    /// (`pin_model.rs::pin_transport_live`, `PinnedPreview::transport_live`).
    pub(super) transport_live: bool,
    /// Bar for a played picture (GIF/APNG/animated WebP): seek is by frame, far control is FPS
    /// (`pin_model.rs::is_played_picture`).
    pub(super) transport_animated: bool,
    /// Start button is this app's frame hold, not a player pause (same kinds as
    /// `transport_animated`; `pin_model.rs::is_played_picture`).
    pub(super) transport_controllable: bool,
    /// Played-picture pace and FPS slider state (see `PinFps` in `pin_model.rs`).
    pub(super) fps: PinFps,
    /// `(1-based frame, total frames)` while a hand drags a played picture's track; `None`
    /// outside a drag or when no frame timeline exists (`animation_total`).
    pub(super) frames: Option<(usize, usize)>,
    /// FPS panel geometry while `fps.open`, else `None`; same ask-the-pin rule as `volume_popup`
    /// (`pinned_fps_geometry`).
    pub(super) fps_popup: Option<pin_chrome::VolumePopup>,
    pub(super) playing: bool,
    pub(super) position: Option<f64>,
    pub(super) duration: Option<f64>,
}

/// Whether the pin shows a working text page (the caption `Read only` pill): `true` iff
/// `CURRENT_MEDIA.text_state` is `Some`. `text_state` exists only for pinned `Text` and pinned
/// archive/Peazip listings (`load.rs::painted_text_media`, built under `options.full_mode`, which
/// `media_data.rs::current_text_options` sets to `pinned()`); pictures, films, sound cards and
/// bubbles carry none.
///
/// XREF: caption pill `pin_chrome::Caption::read_only`; key/caret roads use
/// `text_caret::holds_a_page` (same `text_state`, plus non-empty lines and the published
/// `TEXT_PREVIEW_HOLDING`).
pub(super) fn pinned_read_only() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.text_state.is_some()))
        .unwrap_or(false)
}

/// One repaint's caption tooltip as an owned value: anchor and displayed text.
///
/// Owned, not borrowed: `pin_state` is released before drawing, so the text must be copied out
/// under the lock rather than borrowed across the paint.
pub(super) struct PinTooltipPaint {
    pub(super) anchor: PinTooltipAnchor,
    pub(super) text: String,
}

/// What a caption tooltip hangs off: a caption button, or the Filename/Detail text run.
/// Text runs anchor to their own columns; a caption narrowed past its name anchors Filename to
/// the empty title room `0..name_right` (`pin_chrome::CaptionTextLayout::run_anchor`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum PinTooltipAnchor {
    Button(pin_chrome::CaptionButton),
    Filename,
    Detail,
}

/// Snapshot of everything one pinned-window repaint needs, read from the pin under one lock.
///
/// `pin_state` is dropped before asking media/player state: `pin_frame_playhead` and
/// `animation_total` re-lock it via `pinned_media_owner` (self-deadlock if held), and
/// `pin_playhead`/`pin_duration`/`pin_is_playing` call `video_player` COM (`GetCurrentTime`,
/// `GetDuration`) or lock `CURRENT_MEDIA`. `pin_lifecycle.rs::pin_media_is_alive` lets go for
/// the same kind of reason.
pub(super) fn pinned_paint() -> Option<PinnedPaint> {
    // Document mode read before pin_state: full_mode_button_offered locks CURRENT_MEDIA
    // (pin_geometry::current_media_type); the_pinned_document_is_full is an atomic.
    let full_mode = full_mode_button_offered().then(the_pinned_document_is_full);
    let document_viewer =
        current_media_type() == Some(MediaType::Pdf) && the_pinned_document_is_full();
    // PinInfo verbosity read before pin_state is held (same order as pinned_caption_text_layout):
    // detail_in(info_mode) needs no config lock under the pin lock.
    let info_mode = current_pin_info_mode();
    let mut paint = {
        let pinned = pin_state()?;
        let pin = pinned.pin()?;
        let (width, height) = pin.window_size();
        // Caption title = file name; `caption_tooltip_text` also needs it for Filename/Detail
        // wording. No path is stored in `PinnedPaint`: `pin_frame_playhead` re-reads it from the
        // pin via `pinned_media_owner`, and `src/formats/animation_frames.rs::timeline` caches
        // by path + mtime + len.
        let title = pin
            .path
            .file_name()
            .map(|name| name.to_string_lossy().to_string())
            .unwrap_or_default();
        let detail = pin.info.detail_in(info_mode);
        let tooltip = pin
            .tooltip
            .shown
            .and_then(|button| {
                pin.tooltip.text_for(button).map(|text| PinTooltipPaint {
                    anchor: PinTooltipAnchor::Button(button),
                    text,
                })
            })
            .or_else(|| {
                pin.tooltip
                    .text_shown
                    .map(|part| PinTooltipPaint {
                        anchor: match part {
                            pin_chrome::CaptionTextPart::Filename => PinTooltipAnchor::Filename,
                            pin_chrome::CaptionTextPart::Detail => PinTooltipAnchor::Detail,
                        },
                        text: pin_chrome::caption_tooltip_text(part, &title, &detail),
                    })
                    .filter(|tooltip| !tooltip.text.is_empty())
            });

        PinnedPaint {
            width,
            height,
            resizing: matches!(
                pin.dragging.map(|drag| drag.action),
                Some(PinDragAction::Resize(_))
            ),
            caption_height: pin.caption,
            transport_height: pinned_transport_height(pin.dpi, pin.transport_bar),
            playlist: pin_playlist::playlist_rows(pin),
            zoom: pin.zoom,
            overlay: pin.overlay,
            // No caption band for kinds without one (`pin.caption == 0`, e.g. sound cards).
            // `caption_fits` is only `width > 0`
            // (`src/text/pin_chrome/caption.rs::caption_fits`), so a narrow window keeps its
            // strip: name ellipsized then dropped, buttons dropped from the left; press geometry
            // (`pin_input.rs::pinned_caption_geometry`) asks the same.
            caption: pin.caption > 0
                && pin.chrome.caption
                && pin_chrome::caption_fits(width, pin.dpi, pin.frame != PinFrame::None),
            bar: pin.chrome.bar,
            dpi: pin.dpi,
            loading: pin_arc_angle(),
            title,
            // Formatted from facts captured at take-up against the current `PinInfoMode`; no file
            // read on a paint (`PinInfo::detail_in`).
            detail,
            // `pinned_read_only()`: true only with `text_state` (pinned text/archive listing);
            // other kinds must not get the `Read only` pill.
            read_only: pinned_read_only(),
            maximized: pin.restore.is_some(),
            maximizable: pin.frame != PinFrame::None,
            // Detach is live only in this process's pinned window; a detached window draws it in
            // the spent ink and `caption_button_at` refuses it (`app::detach::is_detached`).
            detachable: !crate::app::detach::is_detached(),
            always_on_top: pin_always_on_top(),
            full_mode,
            document_viewer,
            hovered: pin.hovered,
            pressed: pin.pressed,
            tooltip,
            position: None,
            duration: None,
            playing: false,
            transport: pin.transport,
            volume: pin.volume,
            transport_animated: pin.transport_animated,
            transport_controllable: pin.transport_controllable,
            fps: pin.fps,
            frames: None,
            fps_popup: None,
            volume_popup: None,
            find_bar: None,
            transport_live: pin.transport_live,
        }
    };

    // `pinned_volume_geometry` re-locks `pin_state`, so ask after the guard above is dropped;
    // placement comes from `pinned_volume_panel`, shared with press/drag hit-tests.
    paint.volume_popup = pinned_volume_geometry();
    // Same ask-after-drop rule for the FPS panel (`pinned_fps_geometry`).
    paint.fps_popup = pinned_fps_geometry();

    // Same ask-after-drop rule: `text_find::find_bar` locks pin and media and returns the card
    // placement that presses are hit-tested against.
    paint.find_bar = text_find::find_bar();

    // Playhead in seconds (or share of run while dragging). `transport_animated`: frame-timeline
    // seconds of the current frame / drag share (`pin_frame_playhead`,
    // `src/formats/animation_frames.rs`). Else: drag aim `PinTransport::seeking`, or
    // `pin_playhead`.
    let transport = paint.transport;
    paint.position = match paint.transport_animated {
        true => pin_frame_playhead(paint.fps.seeking),
        false => transport.seeking.or_else(|| pin_playhead(&transport)),
    };
    paint.duration = pin_duration(&transport);
    paint.playing = pin_is_playing(&transport);
    // `(1-based frame, total)` while a hand drags a played picture's track: same timeline walk as
    // the playhead (`animation_total`); `None` outside a drag or without a timeline.
    paint.frames = match (paint.transport_animated, paint.fps.seeking_frame) {
        (true, Some(frame)) => animation_total().map(|total| (frame + 1, total)),
        _ => None,
    };

    Some(paint)
}

/// Destination region for composing a frame into part of a layered surface: BGRA top-down bytes,
/// row stride `width * 4` bytes, band rows `origin_y..origin_y + height`.
pub(super) struct BandTarget<'a> {
    pub(super) out: &'a mut [u8],
    pub(super) width: u32,
    pub(super) origin_y: u32,
    pub(super) height: u32,
    /// Where the media lands in the band: `(left, top, width, height)` from the band's top-left;
    /// `(0, 0, band_w, band_h)` for every caller but a zoomed/panned pin, whose picture can be
    /// larger than the band and shifted (`PinZoom::picture_box`).
    ///
    /// CONTRACT: pixels outside this box are left untouched — a caller wanting a backdrop around a
    /// picture smaller than the band fills it first (`fill_band_backdrop`). This whole-pixel box is
    /// what the picture is written *into*; the sub-pixel place it is drawn at is `exact`.
    pub(super) frame: (i32, i32, i32, i32),
    /// Exact where the picture lands, same coordinate space and units as `frame` but `f32`:
    /// band-local `(left, top, width, height)` (`PinZoom::picture_place`). The sampler maps
    /// through this, not `frame`: a whole-pixel map makes a smoothly moving zoom step a pixel at
    /// each half-pixel crossing, read as a backward jolt at the end of a zoom.
    ///
    /// Callers with no sub-pixel motion set it equal to `frame`; sampler tests pass fractional
    /// values.
    pub(super) exact: (f32, f32, f32, f32),
}

/// Compose a pinned window's media frame into its band, picking the cheapest correct road.
///
/// ORDER: if `frame == (0, 0, band_w, band_h)` and source size == band -> row-for-row
/// (`compose_preview_pixels_into_band`, ordinary paint); else if `opaque` and source size ==
/// `frame` size -> `copy_frame_into_band` (1:1 decoded-size copy); else `resample_into_band`.
///
/// WHY own sampler, not GDI `StretchBlt`: `HALFTONE` StretchBlt for opaque frames measured
/// 16 ms / 33 ms / 50 ms per frame on a 2490x1400 band (enlarge 1.33x, up from file pixels 1.5x,
/// shrink) vs 4.3 / 3.7 / 2.0 ms for the sampler; a 144 Hz frame is 6.9 ms. The resampled frame is
/// replaced by the properly laid-out one when the drag/zoom settles.
pub(super) fn compose_media_into_band(
    bgra: &[u8],
    width: u32,
    height: u32,
    band: (u32, u32),
    background: TransparentBackground,
    opaque: bool,
    mut target: BandTarget<'_>,
) {
    if width == 0 || height == 0 || band.0 == 0 || band.1 == 0 {
        return;
    }

    // Row-for-row only when source == band size AND the frame fills the whole band; a frame
    // landing on part of the band never takes this road, since rows outside `frame` belong to
    // the caller (see `BandTarget::frame`).
    let frame = target.frame;
    let lands_on_everything = frame == (0, 0, band.0 as i32, band.1 as i32);

    if lands_on_everything && (width, height) == band {
        compose_preview_pixels_into_band(bgra, width, height, background, opaque, target);
    } else if !copy_frame_into_band(bgra, (width, height), opaque, &mut target) {
        resample_into_band(bgra, (width, height), band, background, opaque, target);
    }
}

/// Copy an opaque frame drawn at its decoded size (source size == `target.frame` size) into the
/// band row by row; `true` if copied, `false` to fall back to `resample_into_band`.
///
/// CONTRACT: requires `opaque` (alpha frames need per-pixel compositing) and exact source/frame
/// size match; any other size is scaled (`compose_media_into_band`). Columns/rows are clipped to
/// the surface, and out-of-range slice indices end the loop instead of panicking.
pub(super) fn copy_frame_into_band(
    bgra: &[u8],
    source: (u32, u32),
    opaque: bool,
    target: &mut BandTarget<'_>,
) -> bool {
    let (source_width, source_height) = source;
    let frame = target.frame;

    if !opaque || (source_width as i32, source_height as i32) != (frame.2, frame.3) {
        return false;
    }

    let row_bytes = source_width as usize * 4;
    if row_bytes == 0 || source_height == 0 || bgra.len() < row_bytes * source_height as usize {
        return false;
    }

    let (out_width, band_height, origin_y) = (target.width, target.height, target.origin_y);
    let out_row_bytes = out_width as usize * 4;
    let top = origin_y as i32 + frame.1;

    // Clip columns to the surface (picture wholly off one side -> empty) and rows to the band
    // (mostly off screen). GOTCHA: source column = band column - `frame.left`; reading the band's
    // column straight from the frame crops the wrong end of a picture carried past the band's
    // left edge (`frame.left < 0`): a panned/zoomed picture snapped back to its column 0.
    // `resample_into_band` maps the whole frame and has no such offset error.
    let first = frame.0.max(0);
    let last = (frame.0 + frame.2).min(out_width as i32).max(first);
    let source_first = (first - frame.0) as usize;
    let source_last = (last - frame.0) as usize;
    let (first, last) = (first as usize, last as usize);
    let first_row = top.max(origin_y as i32).max(0);
    let last_row = (top + frame.3)
        .min(origin_y as i32 + band_height as i32)
        .max(first_row);
    let out = &mut *target.out;

    for row in first_row as usize..last_row as usize {
        // One-for-one source row: copy path guarantees source height == frame height, and
        // `row - top` is the frame-local row.
        let source_row = (row as i32 - top) as usize;
        let start = row * out_row_bytes;
        let (Some(destination), Some(source)) = (
            out.get_mut(start + first * 4..start + last * 4),
            bgra.get(
                source_row * row_bytes + source_first * 4..source_row * row_bytes + source_last * 4,
            ),
        ) else {
            break;
        };

        destination.copy_from_slice(source);
    }

    true
}

/// `compose_preview_pixels_into` for a band inside a larger surface (window has caption/transport
/// or playlist rows): writes `min(height, band_height)` rows at `origin_y`, centring the frame
/// horizontally if `out` is wider.
///
/// Checkerboard is placed by the frame's own `(col, row)` (x from 0, y = frame row), not by the
/// band row, so a picture keeps the same squares it had at its own size.
pub(super) fn compose_preview_pixels_into_band(
    bgra: &[u8],
    width: u32,
    height: u32,
    background: TransparentBackground,
    opaque: bool,
    target: BandTarget<'_>,
) {
    let BandTarget {
        out,
        width: out_width,
        origin_y,
        height: band_height,
        ..
    } = target;

    if width == 0 || height == 0 || out_width == 0 || band_height == 0 {
        return;
    }

    let row_bytes = width as usize * 4;
    let out_row_bytes = out_width as usize * 4;
    let offset_x = out_width.saturating_sub(width) as usize / 2;
    let start_x = offset_x * 4;
    let rows = (height as usize).min(band_height as usize);

    for (row, src_row) in bgra.chunks_exact(row_bytes).take(rows).enumerate() {
        let destination_row = origin_y as usize + row;
        let start = destination_row * out_row_bytes + start_x;
        let end = start + row_bytes;
        if end > out.len() {
            break;
        }

        let destination = &mut out[start..end];
        if opaque && src_row.len() == row_bytes {
            destination.copy_from_slice(src_row);
            continue;
        }

        compose_preview_row(src_row, destination, background, 0, row as u32, true);
    }
}

/// Bilinear-sample a frame into a band of another size/place: resize-drag and zoom-travel frames
/// (media already in hand, never re-laid out from disk per frame).
///
/// In: straight-alpha BGRA top-down frame. Out: layered-surface pixels per `mode`: `SAMPLE_OPAQUE`
/// writes the sample raw; `SAMPLE_TRANSPARENT` premultiplies keeping alpha (`a == 0` ->
/// `[1,1,1,1]`, the least layered-window hit-test claim); `SAMPLE_BLACK`/`WHITE`/`CHECKERBOARD`
/// blend over that opaque backdrop via `blend_pixel_over` (checkerboard placed in band coords).
///
/// GOTCHA: `exact` (not `frame`) drives the sample grid (`BandTarget::exact`). Mapping is 32.32
/// fixed point (`SAMPLE_ONE`); columns are mapped once per band into `SampleColumn`s, rows split
/// across `resample_threads` scoped threads; SSE4.1 (`walk_sampled_rows_sse41`) and scalar
/// compute the same rounded sum.
///
/// WHY: on a 3440x1440 band the old scalar walk cost 70 ms CPU/frame (10 cores against a 6.9 ms
/// 144 Hz frame); column table + SSE4.1 + physical-core threads measure 7.5 ms CPU.
pub(super) fn resample_into_band(
    bgra: &[u8],
    source: (u32, u32),
    band: (u32, u32),
    background: TransparentBackground,
    opaque: bool,
    target: BandTarget<'_>,
) {
    let BandTarget {
        out,
        width: out_width,
        origin_y,
        height: band_height,
        frame,
        exact,
        ..
    } = target;

    if out_width == 0 || band_height == 0 || frame.2 <= 0 || frame.3 <= 0 {
        return;
    }
    // Reject a non-finite or sub-pixel exact place: caller boxes always have finite >= 1 px
    // extents.
    if !exact.0.is_finite()
        || !exact.1.is_finite()
        || !exact.2.is_finite()
        || !exact.3.is_finite()
        || exact.2 < 1.0
        || exact.3 < 1.0
    {
        return;
    }

    let (source_width, source_height) = source;
    let row_bytes = source_width as usize * 4;
    let expected = row_bytes * source_height as usize;
    if row_bytes == 0 || source_height == 0 || bgra.len() < expected {
        return;
    }

    let out_row_bytes = out_width as usize * 4;
    // Fixed-point source mapping, UNIT: 32.32 (`SAMPLE_ONE` = 2^32 per source pixel). step =
    // source / exact extent, not `frame` (see `BandTarget::exact`: a release moves the extent by a
    // fraction of a pixel per frame and a grid read off `frame` would make the picture step).
    // Columns are hoisted into `columns` below; each row does one multiply (`sample_row_span`),
    // no division in the loops. 16 fraction bits (old walk) truncated the quotient: 1/16 px drift
    // over a 4000 px band, and no room for a place's own fraction.
    let step_x = ((source_width as f64 / exact.2 as f64) * SAMPLE_ONE) as u64;
    let step_y = ((source_height as f64 / exact.3 as f64) * SAMPLE_ONE) as u64;
    // Source point for the frame-left column's center minus half a tap pixel (bilinear center):
    // `(0.5 - (exact.0 - frame.0)) * step_x - SAMPLE_ONE / 2.0`; band column x adds (x - frame.0)
    // steps. Same for y.
    let base_x =
        ((0.5 - (exact.0 - frame.0 as f32) as f64) * step_x as f64 - SAMPLE_ONE / 2.0) as i64;
    let base_y =
        ((0.5 - (exact.1 - frame.1 as f32) as f64) * step_y as f64 - SAMPLE_ONE / 2.0) as i64;
    let rows = (band.1 as usize).min(band_height as usize);

    // Rows to write: band rows `origin_y..origin_y + rows`, clamped to the caller's buffer length.
    let first_row = origin_y as usize;
    let last_row = (first_row + rows).min(out.len() / out_row_bytes);
    if last_row <= first_row {
        return;
    }

    // Columns inside the picture box clipped to `out_width`: mapped once per band into
    // `SampleColumn` (per column: 64-bit multiply, two shifts, three clamps) instead of per pixel
    // per row. Only in-box columns are walked; the rest of the band stays as the caller laid it
    // (`fill_band_backdrop`).
    let x_first = frame.0.max(0) as usize;
    let x_last = ((frame.0 as i64 + frame.2 as i64)
        .min(out_width as i64)
        .max(x_first as i64)) as usize;
    if x_last <= x_first {
        return;
    }
    let columns: Vec<SampleColumn> = (x_first..x_last)
        .map(|x| {
            let offset_x = x as i64 - frame.0 as i64;
            let sx = (offset_x * step_x as i64 + base_x).max(0) as u64;
            let left = ((sx >> 32) as usize).min(source_width as usize - 1);
            let right = (left + 1).min(source_width as usize - 1);

            SampleColumn {
                left: (left * 4) as u32,
                right: (right * 4) as u32,
                wx: ((sx >> 24) & 0xFF) as u32,
            }
        })
        .collect();

    let walk = ScaleWalk {
        bgra,
        source,
        frame,
        x_first,
        columns: &columns,
        step_y,
        base_y,
        row_bytes,
    };
    // Pixel mode fixed once per band (const generic in the row walk): opaque frames write the
    // sample raw; non-opaque use `SAMPLE_TRANSPARENT` (premultiply, keep alpha) or blend over the
    // chosen opaque backdrop (black/white/checkerboard).
    let mode = if opaque {
        SAMPLE_OPAQUE
    } else {
        match background {
            TransparentBackground::Transparent => SAMPLE_TRANSPARENT,
            TransparentBackground::Black => SAMPLE_BLACK,
            TransparentBackground::White => SAMPLE_WHITE,
            TransparentBackground::Checkerboard => SAMPLE_CHECKERBOARD,
        }
    };

    // Split rows across physical cores: threads write disjoint row chunks and only read shared
    // `walk`; arithmetic and output are identical to one thread (`resample_threads`).
    let rows_each = (last_row - first_row).div_ceil(resample_threads(last_row - first_row));
    let band_rows = &mut out[first_row * out_row_bytes..last_row * out_row_bytes];
    let walk = &walk;

    std::thread::scope(|scope| {
        for (index, rows_of_a_thread) in band_rows.chunks_mut(rows_each * out_row_bytes).enumerate()
        {
            let first_row_of_a_thread = index * rows_each;

            scope.spawn(move || {
                resample_rows_of_mode(
                    mode,
                    rows_of_a_thread,
                    first_row_of_a_thread,
                    out_row_bytes,
                    walk,
                );
            });
        }
    });
}

/// One destination column's precomputed source mapping: `left`/`right` source byte offsets in a
/// row, `wx` = weight of `right` in 256ths (`left` gets `256 - wx`).
///
/// Built once per band so the 64-bit multiply + clamps of the column map run per column rather
/// than per pixel per row; scalar and SSE walks both read `columns`.
#[derive(Clone, Copy)]
struct SampleColumn {
    left: u32,
    right: u32,
    wx: u32,
}

/// Write mode of `write_sampled_pixel`, selected once per band as const generic `MODE` (no
/// per-pixel branch): raw opaque sample, premultiplied transparent, or blend over an opaque
/// black/white/checkerboard backdrop. Values 0..=4 are passed as `mode: u8` to
/// `resample_rows_of_mode`, which dispatches to `walk_sampled_rows::<MODE>`.
const SAMPLE_OPAQUE: u8 = 0;
const SAMPLE_TRANSPARENT: u8 = 1;
const SAMPLE_BLACK: u8 = 2;
const SAMPLE_WHITE: u8 = 3;
const SAMPLE_CHECKERBOARD: u8 = 4;

/// Read-only state shared by a band's row walks: source pixels/size, frame box, `x_first`,
/// precomputed `columns`, vertical 32.32 mapping (`step_y`, `base_y`) and `row_bytes`.
struct ScaleWalk<'a> {
    bgra: &'a [u8],
    source: (u32, u32),
    frame: (i32, i32, i32, i32),
    x_first: usize,
    columns: &'a [SampleColumn],
    step_y: u64,
    base_y: i64,
    row_bytes: usize,
}

/// Source rows `(top, bottom)` and lower-row weight (`wy`, 256ths) for band row `y`, or `None`
/// when `y` lies outside `frame`'s rows (left as the caller laid it). Clamps to
/// `source_height - 1`.
#[inline(always)]
fn sample_row_span(
    y: usize,
    frame: (i32, i32, i32, i32),
    step_y: u64,
    base_y: i64,
    source_height: usize,
) -> Option<(usize, usize, u32)> {
    let offset_y = y as i32 - frame.1;
    if offset_y < 0 || offset_y >= frame.3 {
        return None;
    }

    let sy = (offset_y as i64 * step_y as i64 + base_y).max(0) as u64;
    let top = ((sy >> 32) as usize).min(source_height - 1);
    let bottom = (top + 1).min(source_height - 1);

    Some((top, bottom, ((sy >> 24) & 0xFF) as u32))
}

/// Write one sampled straight-BGRA `[b, g, r, a]` pixel into `dst` per `MODE`; `x`/`y` are band
/// coordinates (checkerboard placement only).
#[inline(always)]
fn write_sampled_pixel<const MODE: u8>(dst: &mut [u8; 4], [b, g, r, a]: [u8; 4], x: u32, y: u32) {
    match MODE {
        SAMPLE_OPAQUE => *dst = [b, g, r, a],
        SAMPLE_TRANSPARENT => {
            // Zero alpha would be click-through (layered hit-testing follows pixel coverage):
            // write the least claim `[1, 1, 1, 1]`, same rule as `compose_preview_row`.
            if a == 0 {
                *dst = [1, 1, 1, 1];
            } else {
                let alpha = a as u32;
                dst[0] = ((b as u32 * alpha + 127) / 255) as u8;
                dst[1] = ((g as u32 * alpha + 127) / 255) as u8;
                dst[2] = ((r as u32 * alpha + 127) / 255) as u8;
                dst[3] = a;
            }
        }
        SAMPLE_BLACK => blend_pixel_over(&[b, g, r, a], dst, 0, 0, 0),
        SAMPLE_WHITE => blend_pixel_over(&[b, g, r, a], dst, 255, 255, 255),
        _ => {
            let (square_r, square_g, square_b) = checkerboard_color(x, y);
            blend_pixel_over(
                &[b, g, r, a],
                dst,
                square_b as u32,
                square_g as u32,
                square_r as u32,
            );
        }
    }
}

/// Dispatch `mode` (`SAMPLE_*`) to `walk_sampled_rows::<MODE>` for one thread's rows.
fn resample_rows_of_mode(
    mode: u8,
    rows: &mut [u8],
    first_band_row: usize,
    out_row_bytes: usize,
    walk: &ScaleWalk<'_>,
) {
    match mode {
        SAMPLE_OPAQUE => {
            walk_sampled_rows::<SAMPLE_OPAQUE>(rows, first_band_row, out_row_bytes, walk)
        }
        SAMPLE_TRANSPARENT => {
            walk_sampled_rows::<SAMPLE_TRANSPARENT>(rows, first_band_row, out_row_bytes, walk)
        }
        SAMPLE_BLACK => {
            walk_sampled_rows::<SAMPLE_BLACK>(rows, first_band_row, out_row_bytes, walk)
        }
        SAMPLE_WHITE => {
            walk_sampled_rows::<SAMPLE_WHITE>(rows, first_band_row, out_row_bytes, walk)
        }
        _ => walk_sampled_rows::<SAMPLE_CHECKERBOARD>(rows, first_band_row, out_row_bytes, walk),
    }
}

/// Scale one thread's rows into the band's columns with SSE4.1 when available (`x86_64` +
/// `is_x86_feature_detected!("sse4.1")`), else the scalar walk.
///
/// Both roads compute the same four-tap sum weighted in 256ths and rounded once by `32768 >> 16`
/// (`sample_bilinear`, `walk_sampled_rows_sse41`).
fn walk_sampled_rows<const MODE: u8>(
    rows: &mut [u8],
    first_band_row: usize,
    out_row_bytes: usize,
    walk: &ScaleWalk<'_>,
) {
    #[cfg(target_arch = "x86_64")]
    {
        if std::arch::is_x86_feature_detected!("sse4.1") {
            // SAFETY: `sse4.1` was just detected on this machine, satisfying the target-feature
            // precondition of `walk_sampled_rows_sse41`.
            unsafe {
                walk_sampled_rows_sse41::<MODE>(rows, first_band_row, out_row_bytes, walk);
            }
            return;
        }
    }

    walk_sampled_rows_scalar::<MODE>(rows, first_band_row, out_row_bytes, walk);
}

fn walk_sampled_rows_scalar<const MODE: u8>(
    rows: &mut [u8],
    first_band_row: usize,
    out_row_bytes: usize,
    walk: &ScaleWalk<'_>,
) {
    let ScaleWalk {
        bgra,
        source,
        frame,
        x_first,
        columns,
        step_y,
        base_y,
        row_bytes,
    } = walk;
    let source_height = source.1 as usize;
    let span = columns.len() * 4;

    for (row, destination_row) in rows.chunks_exact_mut(out_row_bytes).enumerate() {
        let y = first_band_row + row;
        let Some((top_row, bottom_row, wy)) =
            sample_row_span(y, *frame, *step_y, *base_y, source_height)
        else {
            continue;
        };
        let top = &bgra[top_row * row_bytes..top_row * row_bytes + row_bytes];
        let bottom = &bgra[bottom_row * row_bytes..bottom_row * row_bytes + row_bytes];
        let destination = &mut destination_row[x_first * 4..x_first * 4 + span];

        for (index, (pixel, column)) in destination
            .as_chunks_mut::<4>()
            .0
            .iter_mut()
            .zip(columns.iter())
            .enumerate()
        {
            let sample = sample_bilinear(
                top,
                bottom,
                column.left as usize,
                column.right as usize,
                column.wx,
                wy,
            );
            write_sampled_pixel::<MODE>(pixel, sample, (x_first + index) as u32, y as u32);
        }
    }
}

/// SSE4.1 row walk (`sse4.1` target feature; caller checked it). Horizontal stage: one `pmaddwd`
/// per source row gives 32-bit sums of the two 16-bit-weighted columns for B, G, R, A (bytes
/// widened and paired left/right); vertical stage: `h_top * (256 - wy) + h_bottom * wy`, then
/// `+ 32768`, `>> 16`, pack to 4 bytes. Algebraically identical to `sample_bilinear` (the four
/// weights are the products of the two 256ths weights, sum 65536).
///
/// GOTCHA: `if MODE == SAMPLE_OPAQUE` is const-folded (raw unaligned 4-byte store); other modes
/// go through `write_sampled_pixel`.
/// WHY: 3440x1440 band off a 3840x2160 source: scalar 70 ms CPU/frame -> 7.5 ms CPU over 4
/// threads (144 Hz frame = 6.9 ms).
#[cfg(target_arch = "x86_64")]
#[target_feature(enable = "sse4.1")]
unsafe fn walk_sampled_rows_sse41<const MODE: u8>(
    rows: &mut [u8],
    first_band_row: usize,
    out_row_bytes: usize,
    walk: &ScaleWalk<'_>,
) {
    use std::arch::x86_64::*;

    let ScaleWalk {
        bgra,
        source,
        frame,
        x_first,
        columns,
        step_y,
        base_y,
        row_bytes,
    } = walk;
    let source_height = source.1 as usize;
    let source_base = bgra.as_ptr();
    let zero = _mm_setzero_si128();
    let round = _mm_set1_epi32(32_768);

    for (row, destination_row) in rows.chunks_exact_mut(out_row_bytes).enumerate() {
        let y = first_band_row + row;
        let Some((top_row, bottom_row, wy)) =
            sample_row_span(y, *frame, *step_y, *base_y, source_height)
        else {
            continue;
        };
        // SAFETY: `sample_row_span` clamps `top_row`/`bottom_row` into `0..source_height - 1`;
        // `bgra.len() >= row_bytes * source_height` was checked before the walk.
        let top = source_base.add(top_row * row_bytes);
        let bottom = source_base.add(bottom_row * row_bytes);
        let destination = destination_row.as_mut_ptr().add(x_first * 4);
        let wy_near = 256 - wy;
        let wy_vec = _mm_set1_epi32(wy as i32);
        let wy_near_vec = _mm_set1_epi32(wy_near as i32);

        for (index, column) in columns.iter().enumerate() {
            let wx = column.wx;
            let wx_near = 256 - wx;
            // Weights in `pmaddwd`'s 16-bit lanes: low = near/left `256 - wx`, high = far/right
            // `wx`, paired with `unpacklo_epi8(left, right)` lanes `[L0,R0,L1,R1,L2,R2,L3,R3]`.
            let weights = _mm_set1_epi32(((wx << 16) | wx_near) as i32);
            let load =
                |p: *const u8| -> __m128i { _mm_cvtsi32_si128((p as *const i32).read_unaligned()) };
            let horizontal = |row: *const u8| -> __m128i {
                // SAFETY: `column.left`/`column.right` are byte offsets of columns clamped to
                // `0..source_width - 1`, so each unaligned 4-byte load stays inside this row.
                let left = load(row.add(column.left as usize));
                let right = load(row.add(column.right as usize));
                let paired = _mm_unpacklo_epi8(left, right);
                let wide = _mm_unpacklo_epi8(paired, zero);
                _mm_madd_epi16(wide, weights)
            };
            let h_top = horizontal(top);
            let h_bottom = horizontal(bottom);
            let sum = _mm_add_epi32(
                _mm_mullo_epi32(h_top, wy_near_vec),
                _mm_mullo_epi32(h_bottom, wy_vec),
            );
            let rounded = _mm_srli_epi32::<16>(_mm_add_epi32(sum, round));
            let packed = _mm_packus_epi16(
                _mm_packus_epi32(rounded, rounded),
                _mm_packus_epi32(rounded, rounded),
            );
            let sampled = _mm_cvtsi128_si32(packed) as u32;
            // SAFETY: `x_first + columns.len() == x_last <= out_width`, and each row chunk is
            // exactly `out_row_bytes` bytes, so every 4-byte store lies inside the row.
            let dst = destination.add(index * 4);

            if MODE == SAMPLE_OPAQUE {
                std::ptr::write_unaligned(dst as *mut u32, sampled);
            } else {
                let pixel = &mut *(dst as *mut [u8; 4]);
                write_sampled_pixel::<MODE>(
                    pixel,
                    sampled.to_ne_bytes(),
                    (x_first + index) as u32,
                    y as u32,
                );
            }
        }
    }
}

/// Threads for scaling a band of `rows`: `min(physical_cores, rows / 32).max(1)`.
///
/// Floor 32 rows/thread: spawn costs ~0.2 ms for 8 / 0.36 ms for 16 scoped threads, worth paying
/// for a window-sized band, not a caption strip or thumbnail. Below 32 rows returns 1
/// (`resample_into_band` still spawns one scoped thread).
///
/// WHY physical, not logical cores: rows are independent work, so SMT siblings share execution
/// units and only add CPU time (8C/16T measured: 25 ms CPU for a band 4 threads scale in 9 ms
/// wall) with no wall win.
pub(super) fn resample_threads(rows: usize) -> usize {
    /// Minimum rows per thread before spawning more: 32 (a window band of a few thousand rows ->
    /// every physical core; a few-dozen-row band -> 1).
    const ROWS_A_THREAD_HAS_TO_HAVE: usize = 32;

    if rows < ROWS_A_THREAD_HAS_TO_HAVE {
        return 1;
    }

    physical_cores()
        .min(rows / ROWS_A_THREAD_HAS_TO_HAVE)
        .max(1)
}

/// Physical core count of this machine, computed once per process (`Lazy`).
fn physical_cores() -> usize {
    static CORES: Lazy<usize> = Lazy::new(count_physical_cores);

    *CORES
}

/// Count physical cores via `GetLogicalProcessorInformationEx(RelationProcessorCore)`, falling
/// back to `available_parallelism` (logical processors: may over-count threads, never under).
fn count_physical_cores() -> usize {
    use windows::Win32::System::SystemInformation::{
        GetLogicalProcessorInformationEx, RelationProcessorCore, LOGICAL_PROCESSOR_RELATIONSHIP,
        SYSTEM_LOGICAL_PROCESSOR_INFORMATION_EX,
    };

    let mut length = 0u32;
    // First call with no buffer returns `ERROR_INSUFFICIENT_BUFFER` and fills the required length.
    let _ = unsafe { GetLogicalProcessorInformationEx(RelationProcessorCore, None, &mut length) };
    if length > 0 {
        // `u64` buffer so the pointer is 8-byte aligned for the structs Windows writes.
        let mut buffer = vec![0u64; (length as usize).div_ceil(8)];
        let bytes = buffer.as_mut_ptr() as *mut u8;
        if unsafe {
            GetLogicalProcessorInformationEx(
                RelationProcessorCore,
                Some(bytes as *mut SYSTEM_LOGICAL_PROCESSOR_INFORMATION_EX),
                &mut length,
            )
        }
        .is_ok()
        {
            // Entry header = relationship (u32) + size (u32); walk by entry `size`, never
            // `size_of::<SYSTEM_LOGICAL_PROCESSOR_INFORMATION_EX>()`, which is larger than a core
            // entry and would drop the tail.
            let mut offset = 0usize;
            let mut cores = 0usize;
            while offset + 8 <= length as usize {
                // SAFETY: loop guard keeps the 8-byte header within `length`; buffer holds
                // `length` bytes; unaligned u32 reads only.
                let (relationship, size) = unsafe {
                    (
                        std::ptr::read_unaligned(
                            bytes.add(offset) as *const LOGICAL_PROCESSOR_RELATIONSHIP
                        ),
                        std::ptr::read_unaligned(bytes.add(offset + 4) as *const u32) as usize,
                    )
                };
                if size < 8 || offset + size > length as usize {
                    break;
                }
                if relationship == RelationProcessorCore {
                    cores += 1;
                }
                offset += size;
            }
            if cores > 0 {
                return cores;
            }
        }
    }

    std::thread::available_parallelism()
        .map(|cores| cores.get())
        .unwrap_or(1)
}

/// Fixed-point units per source pixel for the sampler's coordinate mapping: `2^32` (32.32 fixed
/// point).
///
/// WHY 32 fraction bits: 16-bit fraction (old walk) truncated the step quotient -> 1/16 px drift
/// over a 4000 px band (picture creeps while scaled) and no room for the sub-pixel `exact` place;
/// 32 bits leave ~1/100000 px error. Cost is a 64-bit multiply + clamp per band column and per
/// row (`resample_into_band` hoists columns into `SampleColumn`).
pub(super) const SAMPLE_ONE: f64 = 4_294_967_296.0;

/// Bilinear sample of straight-alpha BGRA at a point between four taps: rows `top`/`bottom`,
/// columns at byte offsets `left`/`right`, weights `wx`/`wy` in 256ths (`near = 256 - w`).
/// Weight products sum to 65536; result `[b, g, r, a] = (sum + 32768) >> 16` per channel.
#[inline]
pub(super) fn sample_bilinear(
    top: &[u8],
    bottom: &[u8],
    left: usize,
    right: usize,
    wx: u32,
    wy: u32,
) -> [u8; 4] {
    let (left_near, right_near) = (256 - wx, wx);
    let (top_near, bottom_near) = (256 - wy, wy);

    // Four taps named explicitly (2 row weights x 2 column weights) instead of a corner array
    // with per-tap row selection: avoids per-channel bounds checks/branches and lets the compiler
    // emit vector multiply-adds; a band is millions of these.
    let (top_left, top_right) = (left_near * top_near, right_near * top_near);
    let (bottom_left, bottom_right) = (left_near * bottom_near, right_near * bottom_near);

    let mut sample = [0u8; 4];
    for channel in 0..4 {
        let value = (top[left + channel] as u32) * top_left
            + (top[right + channel] as u32) * top_right
            + (bottom[left + channel] as u32) * bottom_left
            + (bottom[right + channel] as u32) * bottom_right;

        sample[channel] = ((value + 32_768) >> 16) as u8;
    }

    sample
}

/// Draw a pinned text page's caret into the window's premultiplied BGRA `out` (row width
/// `width` px), with the page frame's first row at `band_top.max(0)`.
///
/// Draws only when `text_caret::caret_mark()` is `Some` and `lit` (dark blink half -> nothing),
/// a palette exists, and `CURRENT_MEDIA.text_state` exists (non-text media -> nothing) with
/// `text_preview::caret_rect(&state.lines, caret.at)` finding the caret's line in the painted
/// frame (`None` -> nothing). Delegates to `pin_chrome::paint_text_caret`.
pub(super) fn paint_pin_caret(out: &mut [u8], width: i32, band_top: i32, paint: &PinnedPaint) {
    let Some(caret) = text_caret::caret_mark().filter(|caret| caret.lit) else {
        return;
    };
    let Some(palette) = pin_chrome::ChromePalette::current() else {
        return;
    };
    let Some(rect) = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .and_then(|state| text_preview::caret_rect(&state.lines, caret.at))
    }) else {
        return;
    };

    pin_chrome::paint_text_caret(out, width, rect, band_top.max(0), &palette, paint.dpi);
}

/// Paint the find bar card over a pinned page into the window's premultiplied BGRA `out` (row
/// width `width` px); no-op when `paint.find_bar` is `None` (bar down or media not a text page,
/// `text_find::find_bar`) or no palette exists.
///
/// Panel, control washes and marks go straight into `out`. GDI text is drawn on `FIND_SURFACE`,
/// sized by `pin_chrome::find_bar_surface_size` (card + switch-tooltip row below it), blanked to
/// zero first, then carried across by `pin_chrome::paint_find_bar` (non-zero alpha = text).
pub(super) fn paint_pin_find_bar(out: &mut [u8], width: i32, paint: &PinnedPaint) {
    let (Some(placed), Some(palette)) = (
        paint.find_bar.as_ref(),
        pin_chrome::ChromePalette::current(),
    ) else {
        return;
    };

    let card = &placed.card;
    // Surface = card + the row a hovered switch's tooltip hangs in below it; card text and that
    // tooltip share this DIB and are carried across (`pin_chrome::find_bar_surface_size`,
    // `pin_chrome::paint_find_bar`).
    let wanted = pin_chrome::find_bar_surface_size(card, paint.dpi);
    FIND_SURFACE.with(|cell| {
        let mut surface = cell.borrow_mut();
        if surface
            .as_ref()
            .map(|surface| (surface.width, surface.height))
            != Some(wanted)
        {
            *surface = DibSurface::create(wanted.0, wanted.1);
        }
        let Some(surface) = surface.as_ref() else {
            return;
        };

        // Blank to zero before painting: `carry_text_across` copies only non-zero-alpha pixels
        // (`pin_chrome::paint_find_bar` CONTRACT), so stale runs from the last paint would be
        // carried again.
        let blanked = unsafe {
            std::slice::from_raw_parts_mut(
                surface.bits(),
                surface.width as usize * surface.height as usize * 4,
            )
        };
        blanked.fill(0);

        pin_chrome::paint_find_bar(
            out,
            width,
            &palette,
            card,
            &placed.state,
            surface,
            paint.dpi,
        );
    });
}

/// Paint the caption tooltip (button name or Filename/Detail wording) below the caption in the
/// pin's own premultiplied BGRA `out` (`width * height` pixels), or show it in the tooltip popup.
///
/// ORDER: resolve anchor (`pin_chrome::button_boxes` for a button, `caption_text_layout` +
/// `run_anchor` for a text part) -> measure text width through GDI on `TOOLTIP_SURFACE` -> for a
/// text tooltip (can exceed pin width) or `paint.document_viewer` (Chromium viewer covers the
/// band below the caption) try `paint_pin_tooltip_in_a_popup` and return if it took it -> else
/// hide the popup and paint in-surface at `pin_chrome::tooltip_layout` +
/// `pin_chrome::paint_tooltip`. Missing tooltip, anchor or measured width hides the popup and
/// returns.
///
/// # Safety
///
/// `out` must be the window's own premultiplied BGRA surface of at least `width * height * 4`
/// bytes, with `width`/`height` that surface's own size. `hwnd` may be invalid/absent (popup
/// creation checks `IsWindow`; failure falls back to the in-surface paint).
pub(super) unsafe fn paint_pin_tooltip(
    hwnd: HWND,
    out: &mut [u8],
    width: i32,
    height: i32,
    paint: &PinnedPaint,
    caption_height: i32,
) {
    let (Some(tooltip), Some(palette)) =
        (paint.tooltip.as_ref(), pin_chrome::ChromePalette::current())
    else {
        pin_chrome_strips::hide_the_tooltip_popup();
        return;
    };

    // Anchor from the same layout the caption strip is drawn from: `button_boxes` for a button,
    // `caption_text_layout(...).run_anchor` for Filename/Detail, with the same inputs as the
    // caption paint (dpi, maximizable, full_mode, read_only, loading, title, detail).
    let anchor = match tooltip.anchor {
        PinTooltipAnchor::Button(kind) => pin_chrome::button_boxes(
            width,
            caption_height,
            paint.dpi,
            paint.maximizable,
            paint.full_mode.is_some(),
        )
        .into_iter()
        .find(|button| button.kind == kind)
        .map(|button| button.rect),
        PinTooltipAnchor::Filename | PinTooltipAnchor::Detail => {
            let layout = pin_chrome::caption_text_layout(
                width,
                caption_height,
                paint.dpi,
                paint.maximizable,
                paint.full_mode.is_some(),
                paint.read_only,
                paint.loading.is_some(),
                &paint.title,
                &paint.detail,
            );
            let part = match tooltip.anchor {
                PinTooltipAnchor::Filename => pin_chrome::CaptionTextPart::Filename,
                PinTooltipAnchor::Detail => pin_chrome::CaptionTextPart::Detail,
                PinTooltipAnchor::Button(_) => unreachable!(),
            };
            layout.run_anchor(part)
        }
    };
    let Some(anchor) = anchor else {
        pin_chrome_strips::hide_the_tooltip_popup();
        return;
    };

    // GDI measurement needs a DC (`DibSurface` owns one); `TOOLTIP_SURFACE` persists across
    // paints and is resized to the panel below so text can be drawn on it. Measuring only needs
    // some DC, so an empty surface starts as 1x1 (`pin_chrome::measure_caption_text`).
    let text_width = TOOLTIP_SURFACE.with(|cell| {
        let mut surface = cell.borrow_mut();
        if surface.is_none() {
            *surface = DibSurface::create(1, 1);
        }
        let surface = surface.as_ref()?;
        Some(pin_chrome::measure_caption_text(
            surface,
            &tooltip.text,
            paint.dpi,
        ))
    });
    let Some(text_width) = text_width.filter(|width| *width > 0) else {
        pin_chrome_strips::hide_the_tooltip_popup();
        return;
    };

    // Popup road: text tooltips (the wording can exceed the pin width; an in-surface panel is
    // clamped and cut) and any tooltip over a document viewer (Full Mode Chromium window covers
    // the pin's band below the caption). `place_the_text_tooltip` puts text tooltips below the
    // caption (above if no room); `place_the_tooltip` puts document-viewer tooltips above the
    // anchor, else beside it. The popup is an owned layered window: pin/viewer z-order untouched.
    let text_tooltip = !matches!(tooltip.anchor, PinTooltipAnchor::Button(_));
    if (text_tooltip || paint.document_viewer)
        && paint_pin_tooltip_in_a_popup(
            hwnd,
            &palette,
            &tooltip.text,
            paint,
            anchor,
            text_width,
            text_tooltip,
        )
    {
        return;
    }
    pin_chrome_strips::hide_the_tooltip_popup();

    let Some(panel) =
        pin_chrome::tooltip_layout(width, height, caption_height, anchor, text_width, paint.dpi)
    else {
        return;
    };

    // Panel-sized surface, not window-sized: a tooltip is a few hundred pixels, a full-window
    // BGRA surface is ~33 MB at 4K.
    let wanted = (
        (panel.right - panel.left).max(1) as u32,
        (panel.bottom - panel.top).max(1) as u32,
    );
    TOOLTIP_SURFACE.with(|cell| {
        let mut surface = cell.borrow_mut();
        if surface
            .as_ref()
            .map(|surface| (surface.width, surface.height))
            != Some(wanted)
        {
            *surface = DibSurface::create(wanted.0, wanted.1);
        }
        let Some(surface) = surface.as_ref() else {
            return;
        };

        // Blank to zero before painting: GDI leaves alpha only where it draws, and
        // `pin_chrome::paint_tooltip` carries non-zero-alpha pixels across (stale runs would be
        // drawn twice).
        let blanked = unsafe {
            std::slice::from_raw_parts_mut(
                surface.bits(),
                surface.width as usize * surface.height as usize * 4,
            )
        };
        blanked.fill(0);

        pin_chrome::paint_tooltip(
            out,
            width,
            &palette,
            panel,
            pin_chrome::TooltipText {
                text: &tooltip.text,
                width: text_width,
                surface,
                origin: (panel.left, panel.top),
            },
            paint.dpi as f32 / 96.0,
        );
    });
}

/// Paint `text` into `TOOLTIP_POPUP_PIXELS` (panel_width x panel_height + shadow) and show it in
/// the pin's tooltip popup; `true` if the popup took it.
///
/// `below`: true for a text tooltip. Placement: `place_the_text_tooltip` (below anchor, flipped
/// above if needed) only when `below && !paint.document_viewer`; else `place_the_tooltip` (above
/// anchor, else beside), so a document-viewer tooltip clears Chromium's window.
/// Returns `false` (in-surface tooltip stays the fallback) on zero sizes, missing popup/surface,
/// or `UpdateLayeredWindow` failure.
unsafe fn paint_pin_tooltip_in_a_popup(
    hwnd: HWND,
    palette: &pin_chrome::ChromePalette,
    text: &str,
    paint: &PinnedPaint,
    anchor: RECT,
    text_width: i32,
    below: bool,
) -> bool {
    let (natural_width, panel_height) = pin_chrome::tooltip_panel_size(text_width, paint.dpi);
    if natural_width <= 0 || panel_height <= 0 {
        return false;
    }

    // Anchor in screen coordinates and the work area of the monitor under the anchor's centre:
    // the popup is placed against the display the pin is really on, not the pin's box.
    let (anchor_x, anchor_y) = client_to_screen(hwnd, anchor.left, anchor.top);
    let anchor_screen = RECT {
        left: anchor_x,
        top: anchor_y,
        right: anchor_x + (anchor.right - anchor.left),
        bottom: anchor_y + (anchor.bottom - anchor.top),
    };
    let work = work_area_at(
        (anchor_screen.left + anchor_screen.right) / 2,
        (anchor_screen.top + anchor_screen.bottom) / 2,
    );
    let edge = logical_px(paint.dpi, 4.0);
    let panel_width = natural_width.min((work.right - work.left - 2 * edge).max(1));
    if panel_width <= 0 {
        return false;
    }
    let shadow = pin_chrome::tooltip_shadow(paint.dpi);
    let window_height = panel_height + shadow;
    let cursor = cursor_screen_point();
    let (x, y) = if below && !paint.document_viewer {
        pin_chrome_strips::place_the_text_tooltip(
            anchor_screen,
            (panel_width, window_height),
            work,
            cursor,
            paint.dpi,
        )
    } else {
        pin_chrome_strips::place_the_tooltip(
            anchor_screen,
            (panel_width, window_height),
            work,
            cursor,
            paint.dpi,
        )
    };
    let panel = RECT {
        left: 0,
        top: 0,
        right: panel_width,
        bottom: panel_height,
    };
    let scale = paint.dpi as f32 / 96.0;

    let painted = TOOLTIP_POPUP_PIXELS.with(|pixels_cell| {
        let mut pixels = pixels_cell.borrow_mut();
        let length = panel_width as usize * window_height as usize * 4;
        if pixels.len() != length {
            pixels.resize(length, 0);
        } else {
            pixels.fill(0);
        }
        TOOLTIP_POPUP_SURFACE.with(|surface_cell| {
            let mut surface = surface_cell.borrow_mut();
            let wanted = (panel_width as u32, panel_height as u32);
            if surface
                .as_ref()
                .map(|surface| (surface.width, surface.height))
                != Some(wanted)
            {
                *surface = DibSurface::create(wanted.0, wanted.1);
            }
            let Some(surface) = surface.as_ref() else {
                return false;
            };
            let blanked = unsafe {
                std::slice::from_raw_parts_mut(
                    surface.bits(),
                    surface.width as usize * surface.height as usize * 4,
                )
            };
            blanked.fill(0);
            pin_chrome::paint_tooltip(
                &mut pixels,
                panel_width,
                palette,
                panel,
                pin_chrome::TooltipText {
                    text,
                    width: text_width,
                    surface,
                    origin: (0, 0),
                },
                scale,
            );
            true
        })
    });
    if !painted {
        return false;
    }

    TOOLTIP_POPUP_PIXELS.with(|cell| {
        let pixels = cell.borrow();
        unsafe {
            pin_chrome_strips::show_the_tooltip(
                hwnd,
                &pixels,
                panel_width,
                window_height,
                (x, y),
                pin_always_on_top(),
            )
        }
    })
}

/// Show the hover's loading spinner for `pl` in its wait box: `show_at_the_wait` with
/// `create_loading_media(side, side)`. Refused, with nothing built, unless the hide epoch and
/// pointer item still match `pl` (`hover_still_wanted`, `pointer_on_the_hovered_item`).
pub(super) unsafe fn show_loading_spinner(hwnd: HWND, pl: &PendingLoad) {
    // Refuse an abandoned wait before building anything (no media, frame or window), so a load
    // the hook already dismissed cannot blink a box on screen. Holding the `HIDDEN_EPOCH` guard
    // across check + show makes them one step against `hide_preview`; the pointer check is the
    // same one the reveal uses (`pointer_on_the_hovered_item`, `POINTER_ITEM_BOX`).
    let hidden = HIDDEN_EPOCH.lock().ok();
    if !hover_still_wanted(&hidden, pl) || !pointer_on_the_hovered_item() {
        return;
    }

    show_at_the_wait(
        hwnd,
        pl,
        create_loading_media(pl.spinner_side, pl.spinner_side),
    );
}

/// How long a hover failure mark stays up before coming down, UNIT: ms (`3000`). Long enough to
/// read without lingering over the file it says nothing about.
pub(super) const FAILURE_MARK_MS: u64 = 3000;

/// Whether the hover failure mark has stood `FAILURE_MARK_MS` and should come down.
///
/// Read from `CURRENT_MEDIA`, not a loop timer: only `MediaType::Unplayable` with
/// `loading_start: Some` is a hover mark — a pinned failure cross is also `Unplayable` but
/// `unplayable_media` leaves `loading_start: None`, and a pin/other file that replaced the mark
/// has another kind, so neither is taken down by a mark's clock (`show_failure_mark`).
pub(super) fn failure_mark_due() -> bool {
    let Ok(media) = CURRENT_MEDIA.lock() else {
        return false;
    };

    media
        .as_ref()
        .filter(|media| matches!(media.media_type, MediaType::Unplayable))
        .and_then(|media| media.loading_start)
        .is_some_and(|up_at| up_at.elapsed() >= Duration::from_millis(FAILURE_MARK_MS))
}

/// Show the hover failure mark for `pl` in the wait's own box: `unplayable_media` cross, same
/// position/size as the spinner (`pl.spinner_pos`/`spinner_side`), not following the pointer.
/// Stamps `loading_start = now` so `failure_mark_due` removes it after `FAILURE_MARK_MS`.
///
/// Returns `false` without showing when the hover was abandoned or the pointer left the item
/// (`hover_still_wanted`, `pointer_on_the_hovered_item`).
pub(super) unsafe fn show_failure_mark(hwnd: HWND, pl: &PendingLoad) -> bool {
    let hidden = HIDDEN_EPOCH.lock().ok();
    if !hover_still_wanted(&hidden, pl) || !pointer_on_the_hovered_item() {
        return false;
    }

    let mut mark = unplayable_media((pl.spinner_side, pl.spinner_side));
    // The removal clock rides on the frame (`loading_start`), not a loop timer: `failure_mark_due`
    // reads what is on screen, so a mark replaced by a pin or another file is already gone.
    mark.loading_start = Some(Instant::now());
    show_at_the_wait(hwnd, pl, mark);

    true
}

/// End a hover wait that produced nothing: cancel the in-flight load and clear `CURRENT_MEDIA`
/// (`cancel_background_work`; the mark, not the failed frame, is what the window holds), then
/// show the failure mark for `pending_load`; if no mark was shown (hover abandoned or no pending
/// load) hide `hwnd`.
pub(super) unsafe fn take_the_wait_as_failed(hwnd: HWND, pending_load: &mut Option<PendingLoad>) {
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(ref mut existing) = *current {
            existing.cancel_background_work();
        }
        *current = None;
    }

    if !pending_load
        .take()
        .is_some_and(|pl| show_failure_mark(hwnd, &pl))
    {
        let _ = ShowWindow(hwnd, SW_HIDE);
    }
}

/// Put a hover wait's box at `pl.spinner_pos` (side `pl.spinner_side`) holding `media` — the
/// spinner arc while loading, or the failure mark.
///
/// ORDER: a hidden window is moved first (`MoveWindow`), then `media` is installed and painted,
/// then the window is shown (`SetWindowPos(SWP_SHOWWINDOW)` + `ShowWindow(SW_SHOWNOACTIVATE)`);
/// moving while hidden avoids a `WM_DPICHANGED` reset discarding the fresh frame, and painting
/// before showing avoids flashing the previous surface at the new place. A visible window is not
/// moved ahead of its frame (a layered window stretches its existing surface into a new box
/// until the next paint), so the paint's `UpdateLayeredWindow` applies place, size and surface
/// together first (`render_layered_preview_at`).
unsafe fn show_at_the_wait(hwnd: HWND, pl: &PendingLoad, media: MediaData) {
    let (x, y) = pl.spinner_pos;
    let side = pl.spinner_side as i32;

    // Hidden window: move before installing the frame (a display-scale crossing can send
    // `WM_DPICHANGED` and discard a just-installed frame). Visible window: do not move first — a
    // layered window stretches its current surface to the new box until paint, so place+size
    // land with `UpdateLayeredWindow` in `render_layered_preview_at` (then `SetWindowPos`).
    let visible = IsWindowVisible(hwnd).as_bool();
    if !visible {
        let _ = MoveWindow(hwnd, x, y, side, side, false);
    }

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    if visible {
        render_layered_preview_at(hwnd, x, y);
    } else {
        render_layered_preview(hwnd);
    }
    pin_lifecycle::cancel_deferred_preview_hide();
    let _ = SetWindowPos(
        hwnd,
        band_place(),
        x,
        y,
        side,
        side,
        SWP_NOACTIVATE | SWP_SHOWWINDOW,
    );
    let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
}
