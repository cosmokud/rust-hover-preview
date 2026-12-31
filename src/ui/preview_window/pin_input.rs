//! Pointer input on a pinned window: cursor/client conversions, `WM_MOUSEMOVE` hover and active
//! drag routing, and press/release hit-testing for caption, transport bar, volume/FPS popups,
//! playlist band and sound card controls.

use super::playback_trace::note_playback_trace;
use super::*;
use windows::Win32::Graphics::Gdi::ScreenToClient;
use windows::Win32::UI::WindowsAndMessaging::GetClientRect;

/// Cursor position in screen coordinates (`GetCursorPos`); drags are measured in screen space
/// because a resize moves the window's own origin under a client coordinate.
/// GOTCHA: `#[cfg(test)]` falls back to `Some((0, 0))` when `GetCursorPos` fails; non-test `None`.
pub(super) fn cursor_screen_point() -> Option<(i32, i32)> {
    let mut point = POINT::default();
    if unsafe { GetCursorPos(&mut point) }.is_ok() {
        Some((point.x, point.y))
    } else {
        #[cfg(test)]
        {
            Some((0, 0))
        }
        #[cfg(not(test))]
        {
            None
        }
    }
}

/// Translate window-client `(x, y)` to screen coordinates (`ClientToScreen`).
/// Callers: menu presses because menu panels live in their own window over the screen
/// (`src/ui/preview_window/pin_menu_window.rs`), document-viewer hit area (`a_documents_press`),
/// tooltip anchors (`paint.rs`), playlist drag row (`pin_playlist::screen_y`).
/// GOTCHA: on `ClientToScreen` failure (test/stand-in HWND) returns `(x, y)` unchanged, treating
/// screen and client coordinates as one so test numbers stay meaningful.
pub(super) fn client_to_screen(hwnd: HWND, x: i32, y: i32) -> (i32, i32) {
    let mut point = POINT { x, y };
    if unsafe { ClientToScreen(hwnd, &mut point) }.as_bool() {
        (point.x, point.y)
    } else {
        (x, y)
    }
}

/// Screen point -> `(client_x, client_y, client_width)` for `hwnd` via `GetClientRect` +
/// `ScreenToClient`; inverse of `client_to_screen`, with no fallback (`None` if either call fails).
/// Clients: playlist tick/hover (`pin_playlist::pin_playlist_hover_refresh`) and menu row naming
/// (`pin_playlist::name_the_row_a_menu_is_over`); the live client rect is authoritative because a
/// window need not sit at the box the pin layout projects.
/// UNIT: input screen px; output client px + `RECT::right` (client width).
pub(super) fn the_point_in_the_window(hwnd: HWND, (x, y): (i32, i32)) -> Option<(i32, i32, i32)> {
    let mut point = POINT { x, y };
    let mut client = RECT::default();
    unsafe {
        GetClientRect(hwnd, &mut client).ok()?;
        if !ScreenToClient(hwnd, &mut point).as_bool() {
            return None;
        }
    }

    Some((point.x, point.y, client.right))
}

/// Media box implied by a window box: window less `caption` above and transport-bar height plus
/// `playlist` rows below; overlay-chrome kinds return `window` unchanged (`pin_overlay_chrome`).
/// `playlist` is the window rows of a pinned sound's playlist band (`pin_playlist::playlist_rows`),
/// never card content: inverse of `pinned_window_box_of` only together with that band. Passing the
/// band rows back as content grows the card by a band, then the window by that card plus a band
/// again -- a card that stretches and a window that walks off screen one move at a time (see
/// `src/ui/preview_window/pin_model.rs::pinned_band_rows`, `pin_geometry.rs::apply_pin_drag`).
pub(super) fn content_box_of(
    window: ScreenRegion,
    dpi: u32,
    transport: bool,
    overlay: bool,
    caption: i32,
    playlist: i32,
) -> ScreenRegion {
    if overlay {
        return window;
    }

    (
        window.0,
        window.1 + caption,
        window.2,
        window.3 - pinned_transport_height(dpi, transport) - playlist.max(0),
    )
}

/// `WM_MOUSEMOVE` on a pinned window (`x, y` client px): if a drag/seek/knob/band gesture is
/// active, routes the move there and returns; otherwise updates hover state for caption buttons,
/// transport bar, sound card controls/window buttons/facts line, find-bar card and playlist band,
/// repaints when any changed, and syncs the chrome strips when `refresh_pin_chrome` changed.
pub(super) unsafe fn pinned_mouse_move(hwnd: HWND, x: i32, y: i32) {
    let Some(caption) = pinned_caption_geometry() else {
        return;
    };

    let dragging = {
        let Some(pinned) = pin_state() else {
            return;
        };
        pinned.pin().and_then(|pin| pin.dragging)
    };

    if dragging.is_some() {
        apply_pin_drag(hwnd);
        return;
    }

    // Active volume-knob drag: level aim, not a window move (`pinned_volume_drag`).
    if pinned_volume_drag(hwnd, y) {
        return;
    }

    // Active FPS-knob drag: pace aim (`pinned_fps_drag`).
    if pinned_fps_drag(hwnd, y) {
        return;
    }

    // Active transport-bar drag: seek aim (`pinned_transport_drag`).
    if pinned_transport_drag(hwnd, x) {
        return;
    }

    // Active playlist-band gesture (height edge, scrollbar thumb or search selection); a Top-edge
    // resize carries the window with the band, a Bottom-edge one changes height with top-left fixed
    // (`pin_playlist::drag`).
    if pin_playlist::drag(hwnd, x, y) {
        return;
    }

    let hovered = (caption.wanted && y < caption.height)
        .then(|| caption_button_at(x, y, &caption))
        .flatten();
    let (hovered_changed, chrome_changed) = {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };

        // Ask the chrome question the tick asks (`refresh_pin_chrome` -> `pin_chrome_near` bands
        // around the window box, not window-hover state) on every move: a press can arrive in the
        // same message batch as the move that brought the pointer, and the tick would answer a
        // strip too late for a click already in flight. `pin_chrome_is_held_down` keeps both strips
        // down during a hosted-film handover.

        let hovered_changed = pin.hovered != hovered;
        pin.hovered = hovered;
        // Ask `refresh_pin_chrome` with this move's point mapped client -> screen (`window_box`
        // origin), not by writing a `pin.chrome` flag here: a flag set here alone leaves the tick
        // finding the state already true, so neither repaints and the strip stays off screen.
        // Return value: whether anything changed (`pin_chrome_layout.rs::refresh_pin_chrome`).
        let window = pin.window_box();
        let chrome_changed =
            refresh_pin_chrome(pin, Instant::now(), Some((window.0 + x, window.1 + y)));
        (hovered_changed, chrome_changed)
    };

    // Transport-bar hover (`TransportPart` under the pointer): the other chrome strip's light.
    let transport_hovered = pinned_transport_geometry().and_then(|bar| {
        (bar.wanted && y >= bar.top)
            .then(|| pin_chrome::transport_part_at(bar.shape(), x, y - bar.top))
            .flatten()
    });
    let transport_changed = pin_state()
        .and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            let changed = pin.transport.hovered != transport_hovered;
            pin.transport.hovered = transport_hovered;
            Some(changed)
        })
        .unwrap_or(false);

    // Sound-card hover: command-row control under the pointer (`pin_audio_control_at` filtered by
    // `pin_audio_control_revealed`), window buttons (`pin_audio_window_buttons_at`) and facts line
    // (`pin_audio_facts_at`). A sound has no caption/transport strips (`pin_transport_kind` false),
    // so the card is its only strip; asked on moves as on the tick so a press in the same message
    // batch finds the hover set.
    let audio_changed = pin_state()
        .and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            let hovered = pin_audio_control_at(pin, x, y)
                .filter(|control| pin_audio_control_revealed(pin, y, *control));
            let shown = pin_audio_window_buttons_at(pin, x, y);
            let on_the_line = pin_audio_facts_at(pin, x, y);
            let changed = pin.audio_hovered != hovered
                || pin.audio_window_buttons != shown
                || pin.audio_facts_hovered != on_the_line;
            pin.audio_hovered = hovered;
            pin.audio_window_buttons = shown;
            pin.audio_facts_hovered = on_the_line;

            // Card is a media frame, not chrome: mark `AUDIO_CARD_DIRTY` so the card repaints; a
            // bare window repaint reuses the cached card with the old button lit (same rule as
            // `pin_audio_hover_refresh` on the tick).
            if changed {
                AUDIO_CARD_DIRTY.store(true, Ordering::Release);
            }
            Some(changed)
        })
        .unwrap_or(false);

    // Find-bar card over a pinned page: answers whether the hovered control changed (not whether
    // the pointer moved) because a repaint here is a band copying the whole page frame
    // (`text_find::hover`).
    let find_changed = text_find::hover(x, y);

    // Playlist band under a pinned sound's card: whether band hover/marquee changed
    // (`pin_playlist::hover`).
    let playlist_changed = pin_playlist::hover(x, y);

    if hovered_changed
        || chrome_changed
        || transport_changed
        || audio_changed
        || find_changed
        || playlist_changed
    {
        render_layered_preview(hwnd);
    }

    // `refresh_pin_chrome` already wrote `pin.chrome`; sync the child strips now instead of
    // waiting for the tick (whose `refresh_pin_chrome` would then report no change) -- see
    // `sync_the_chrome_strips`.
    if chrome_changed {
        pin_chrome_strips::sync_the_chrome_strips();
    }
}

/// Pointer hit-test inputs for a pinned window's caption: strip geometry (`height`, `width`,
/// `dpi`), frame/maximize/Full-Mode facts, and whether the strip is showing (`wanted`).
pub(super) struct PinnedCaption {
    /// Caption strip height in physical px (`PinnedPreview::caption`); passed to
    /// `pin_chrome::button_at` and used as the `y < height` caption-band test. `0` for a sound
    /// (`pinned_caption_height` is 0 for `MediaType::Audio`), so every `y < height` hover/press
    /// test is false and the card stays a card without a title bar.
    pub(super) height: i32,
    /// Display DPI (`pin.dpi`).
    pub(super) dpi: u32,
    /// Window client width in physical px (`pin.window_size().0`).
    pub(super) width: i32,
    /// Frame kind: `PinFrame::None` (unframed sound card) passes `maximizable = false` to
    /// `pin_chrome::button_at`; `Shaped`/`Free` are framed.
    pub(super) frame: PinFrame,
    /// Whether this kind offers the caption's Full Mode button: `full_mode_button_offered`
    /// (`a_document_kind(current_media_type())`), same answer paint and `publish_pin_button_boxes`
    /// pass as `full_mode_offered` to `pin_chrome::button_at`/`button_boxes`.
    pub(super) full_mode_offered: bool,
    /// Whether the caption strip is showing: `pin.chrome.caption && caption_fits(width)` with
    /// `caption_fits` = `width > 0`. When false, `pinned_press_on` skips `caption_button_at` and
    /// the band falls through to `press_carries_the_pin` (overlay strips show on pointer arrival;
    /// band kinds are always on -- `PinChrome`).
    pub(super) wanted: bool,
}

/// Caption button under `(x, y)` (client px) via `pin_chrome::button_at`, or `None`.
/// `None` for Detach while this process's window is detached (`crate::app::detach::is_detached`):
/// paint keeps the box as a spent state (`Caption::detachable == false`, `palette.number` ink,
/// `src/text/pin_chrome/caption.rs::paint_button`), but no hover is reported and no press arms it.
fn caption_button_at(x: i32, y: i32, caption: &PinnedCaption) -> Option<pin_chrome::CaptionButton> {
    let button = pin_chrome::button_at(
        x,
        y,
        caption.width,
        caption.height,
        caption.dpi,
        caption.frame != PinFrame::None,
        caption.full_mode_offered,
    )?;

    let detached = crate::app::detach::is_detached();
    let offered = !(detached && button == pin_chrome::CaptionButton::Detach);
    offered.then_some(button)
}

/// Caption hit-test geometry for the installed pin; `None` when no pin or collapsed.
/// ORDER: `full_mode_button_offered` locks `CURRENT_MEDIA`, so it is read before `PIN_STATE`
/// (same read-before-lock order as paint).
pub(super) fn pinned_caption_geometry() -> Option<PinnedCaption> {
    let full_mode_offered = full_mode_button_offered();
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    (!pin.collapsed).then(|| {
        let (width, _) = pin.window_size();
        PinnedCaption {
            height: pin.caption,
            dpi: pin.dpi,
            width,
            frame: pin.frame,
            full_mode_offered,
            // `caption_fits` is only `width > 0` (`src/text/pin_chrome/caption.rs::caption_fits`);
            // `pin_chrome::button_boxes` drops buttons from the left as width shrinks, so a narrow
            // bar keeps `wanted` true while `button_at` can find nothing -- the band then falls
            // through to `press_carries_the_pin`.
            wanted: pin.chrome.caption
                && pin_chrome::caption_fits(width, pin.dpi, pin.frame != PinFrame::None),
        }
    })
}

/// Caption written-line layout for `pin` (already in hand): title from `pin.path` file name,
/// detail `pin.info.detail_in(info_mode)`, loading from `pin_arc_angle().is_some()`, passed to
/// `pin_chrome::caption_text_layout` with caller-supplied `info_mode`, `read_only`,
/// `full_mode_offered`.
/// CONTRACT: facts are parameters so no `CONFIG`/`CURRENT_MEDIA` read is needed here while
/// `PIN_STATE` is held; `pinned_caption_text_layout` reads them before taking `PIN_STATE` (same
/// order as `paint.rs::pinned_paint`).
pub(super) fn caption_text_layout_for(
    pin: &PinnedPreview,
    info_mode: crate::config::config::PinInfoMode,
    read_only: bool,
    full_mode_offered: bool,
) -> pin_chrome::CaptionTextLayout {
    let (width, _) = pin.window_size();
    let title = pin
        .path
        .file_name()
        .map(|name| name.to_string_lossy().to_string())
        .unwrap_or_default();
    let detail = pin.info.detail_in(info_mode);
    pin_chrome::caption_text_layout(
        width,
        pin.caption,
        pin.dpi,
        pin.frame != PinFrame::None,
        full_mode_offered,
        read_only,
        pin_arc_angle().is_some(),
        &title,
        &detail,
    )
}

/// Caption written-line layout for the installed pin, or `None` when no pin, collapsed,
/// `pin.caption <= 0`, `!pin.chrome.caption`, or `!caption_fits(width)` (`width <= 0`).
/// ORDER: reads `info_mode` (`CONFIG`), `read_only` and `full_mode_button_offered` (`CURRENT_MEDIA`)
/// before `PIN_STATE`. Caller: `pinned_caption_text_at` (right-click caption text page in
/// `window_proc`); paint/tooltip share the same `pin_chrome::caption_text_layout` inputs/cache.
pub(super) fn pinned_caption_text_layout() -> Option<pin_chrome::CaptionTextLayout> {
    let info_mode = current_pin_info_mode();
    let read_only = pinned_read_only();
    let full_mode_offered = full_mode_button_offered();
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    if pin.collapsed || pin.caption <= 0 || !pin.chrome.caption {
        return None;
    }
    let (width, _) = pin.window_size();
    if !pin_chrome::caption_fits(width, pin.dpi, pin.frame != PinFrame::None) {
        return None;
    }
    Some(caption_text_layout_for(
        pin,
        info_mode,
        read_only,
        full_mode_offered,
    ))
}

/// `CaptionTextPart` under `(x, y)` in window client px (`pinned_caption_text_layout` -> `part_at`).
pub(super) fn pinned_caption_text_at(x: i32, y: i32) -> Option<pin_chrome::CaptionTextPart> {
    pinned_caption_text_layout()?.part_at(x, y)
}

/// Transport-bar geometry and input state for a pinned window (`pinned_transport_geometry` /
/// `pinned_transport_bar_of`): client px box (`top..top+height`, `width`, `dpi`) and the fields
/// `shape()` rebuilds `pin_chrome::BarShape` from.
pub(super) struct PinnedTransportBar {
    /// Window client width in physical px.
    pub(super) width: i32,
    /// First row of the bar, window client px (physical): `window_height - height`.
    pub(super) top: i32,
    /// Bar band height in physical px (`pinned_transport_height(dpi, true)`).
    pub(super) height: i32,
    /// Display DPI (`pin.dpi`).
    pub(super) dpi: u32,
    /// `PinnedPreview::transport_live` -> `BarShape::interactive` (`pin_transport_live`: true for
    /// `Video`/`NativeVideo`, false for animated). Gates Play/Seek hit-testing with
    /// `animated`/`controllable`; the far-end Volume/FPS button answers even when false
    /// (`pin_chrome::transport_part_at` checks it before that gate).
    pub(super) live: bool,
    /// `PinnedPreview::transport_controllable` (`is_played_picture`): start button is this app's
    /// frame hold/release (`hold_the_picture_on_its_frame`); Play release calls
    /// `toggle_the_picture_playback` instead of `toggle_pinned_playback`.
    pub(super) controllable: bool,
    /// Picture that plays (`is_played_picture`: GIF/APNG/animated WebP): seek is a frame share
    /// (`pin_frame_share`), far-end control is `TransportPart::Fps` (no Volume button), and the
    /// start button is the app's own hold (`controllable`).
    pub(super) animated: bool,
    /// `pin.chrome.bar`: bar is showing. When false `pinned_transport_press` declines; for
    /// hides-chrome kinds forced true while volume/FPS popup is open (`refresh_pin_chrome`).
    pub(super) wanted: bool,
    /// `pin_chrome::clock_width(pin_duration(&pin.transport), pin.dpi)`: physical px reserved for
    /// each clock box; `transport_layout` lays the seek track between them, so a different value
    /// than paint reads a different track than the one drawn
    /// (`src/text/pin_chrome/transport.rs::transport_layout`).
    pub(super) clock: i32,
}

impl PinnedTransportBar {
    /// Input shape for `pin_chrome::transport_part_at`/`transport_share_at`; mapping matches
    /// paint's `TransportState` -> `BarShape` (`interactive` = `live`, `controllable`).
    pub(super) fn shape(&self) -> pin_chrome::BarShape {
        pin_chrome::BarShape {
            width: self.width,
            height: self.height,
            dpi: self.dpi,
            interactive: self.live,
            animated: self.animated,
            controllable: self.controllable,
            clock: self.clock,
        }
    }
}

/// Transport bar for the installed pin (`pinned_transport_bar_of` on `PIN_STATE`); `None` when no
/// pin, collapsed or no bar. Locks `PIN_STATE` -- callers already holding it use
/// `pinned_transport_bar_of`.
pub(super) fn pinned_transport_geometry() -> Option<PinnedTransportBar> {
    let pinned = pin_state()?;
    pinned_transport_bar_of(pinned.pin()?)
}

/// `pinned_transport_geometry` for a pin already held: `None` when collapsed or
/// `!pin.transport_bar`. Callers under `PIN_STATE` must use this (`pin_menu::pin_right_click_page`):
/// `pinned_transport_geometry` re-locks the non-reentrant `std::sync::Mutex` and deadlocks.
pub(super) fn pinned_transport_bar_of(pin: &PinnedPreview) -> Option<PinnedTransportBar> {
    if pin.collapsed || !pin.transport_bar {
        return None;
    }

    let (width, height) = pin.window_size();
    let band = pinned_transport_height(pin.dpi, true);

    Some(PinnedTransportBar {
        width,
        top: height - band,
        height: band,
        dpi: pin.dpi,
        live: pin.transport_live,
        controllable: pin.transport_controllable,
        animated: pin.transport_animated,
        wanted: pin.chrome.bar,
        clock: pin_chrome::clock_width(pin_duration(&pin.transport), pin.dpi),
    })
}

/// Left press on the installed pin's transport bar (`(x, y)` client px); answers whether the bar
/// claimed the press.
/// CONTRACT: `false` unless a bar exists, `y >= bar.top`, `bar.wanted`, and `transport_part_at`
/// names a part. Play/Volume/Fps arm `transport.pressed`; Seek arms `transport.seeking` (film) or
/// holds and scrubs the picture (animated). A claimed press calls `SetCapture` and repaints.
/// Release actions live in `pinned_transport_release`.
/// WHY not seek while dragging: one FFmpeg-route seek relaunches the player
/// (`seek_pinned_playback`), so a drag moves the aim and the release seeks once.
pub(super) unsafe fn pinned_transport_press(hwnd: HWND, x: i32, y: i32) -> bool {
    let Some(bar) = pinned_transport_geometry() else {
        return false;
    };
    if y < bar.top || !bar.wanted {
        return false;
    }

    let Some(part) = pin_chrome::transport_part_at(bar.shape(), x, y - bar.top) else {
        return false;
    };

    match part {
        pin_chrome::TransportPart::Play => {
            // Press only arms the button (`pressed`); release acts if still on it: controllable
            // (animated) -> `toggle_the_picture_playback`, else `toggle_pinned_playback`.
            update_pin_transport(|transport| transport.pressed = Some(part));
        }
        pin_chrome::TransportPart::Seek => {
            let share = pin_chrome::transport_share_at(bar.shape(), x);
            let aim = pin_state().and_then(|pinned| {
                pinned
                    .pin()
                    .and_then(|pin| pin_seconds_at(&pin.transport, share))
            });

            // Animated bar: track share -> file frame (`pin_frame_share`; `None` when no timeline
            // was walked or the timeline has <= 1 frame, so decline before capture). Hold playback
            // (`hold_the_picture_on_its_frame(true)`), record `fps.seeking`/`fps.seeking_frame`,
            // show the frame (`take_the_picture_to_frame`), capture and return; drag scrubs frame
            // by frame, release settles (`pinned_transport_release`).
            if bar.animated {
                let Some(frame) = pin_frame_share(share) else {
                    return false;
                };

                hold_the_picture_on_its_frame(true);
                update_pin_fps(|fps| {
                    fps.seeking = Some(share);
                    fps.seeking_frame = Some(frame);
                });
                take_the_picture_to_frame(frame);
                let _ = SetCapture(hwnd);
                render_layered_preview(hwnd);
                return true;
            }

            // WHY return false before the `SetCapture` at the end: `seek_press_arms(aim)` is
            // `aim.is_some()`. The track is hit-testable before the length is known (the bar is
            // drawn between a file step and the probe that fills `PinTransport::duration`), so
            // with no second to seek to there is nothing to arm. Declining leaves the capture
            // untaken; a claimed press with nothing armed has its release arms decline
            // (`pinned_transport_release`) and relies on last-resort capture cleanup
            // (`release_pin_capture`, `finish_pin_drag` no-drag path).
            if !seek_press_arms(aim) {
                return false;
            }
            update_pin_transport(|transport| {
                transport.seeking = aim;
            });
            // The press only records the aim (`transport.seeking`); the film keeps playing under
            // the hand. The end and relaunch belong to the release (`pinned_transport_release` ->
            // `seek_pinned_playback`): an FFmpeg-route seek is a player ended and begun again, and
            // stopping it at press would turn the gesture into a pause. mpv seeks in place when
            // its `mpv_ipc::seek_absolute` lands (failed write falls to relaunch); NativeVideo
            // seeks in place (`video_player::seek`).
        }
        // Volume/FPS buttons arm like Play; the popup toggles on release if still on the button
        // (`pinned_transport_release` -> `toggle_pin_volume` / `toggle_pin_fps`).
        pin_chrome::TransportPart::Volume => {
            update_pin_transport(|transport| transport.pressed = Some(part));
        }
        pin_chrome::TransportPart::Fps => {
            update_pin_transport(|transport| transport.pressed = Some(part));
        }
    }

    let _ = SetCapture(hwnd);
    render_layered_preview(hwnd);
    true
}

/// Bar share (`0.0..=1.0`) -> seek second, clamped `0.0..=duration`; `None` when length unknown.
/// CONTRACT: duration comes from `pin_duration(transport)`, the same source paint uses
/// (`paint.rs::pinned_paint` sets `paint.duration`), so drawn and dragged tracks agree: probe
/// `PinTransport::duration`, else `video_player::duration` for `NativeVideo`, or the mpv length
/// written into `PinTransport::duration` once by `settle_pin_duration`.
pub(super) fn pin_seconds_at(transport: &PinTransport, share: f64) -> Option<f64> {
    pin_duration(transport).map(|duration| (duration * share).clamp(0.0, duration))
}

/// `WM_MOUSEMOVE` while a transport-bar drag is active: answers whether the move was the bar's.
/// CONTRACT: declines unless `transport.seeking` or `fps.seeking` is set. Film: sets
/// `transport.seeking = pin_seconds_at(share)`. Animated: sets `fps.seeking`/`seeking_frame` and,
/// when the frame changed, calls `show_the_frame_of_the_file` (media run / `pin_index` /
/// `pin_scrub` held frame, nearest if the named one is not held), so dragging scrubs frames.
pub(super) unsafe fn pinned_transport_drag(hwnd: HWND, x: i32) -> bool {
    let Some(bar) = pinned_transport_geometry() else {
        return false;
    };

    let dragging = pin_state().and_then(|pinned| {
        pinned
            .pin()
            .map(|pin| pin.transport.seeking.is_some() || pin.fps.seeking.is_some())
    });

    if dragging != Some(true) {
        return false;
    }

    let share = pin_chrome::transport_share_at(bar.shape(), x);
    if bar.animated {
        let frame = pin_frame_share(share);
        let previous =
            pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.fps.seeking_frame));
        with_pin(|pin| {
            pin.fps.seeking = Some(share);
            pin.fps.seeking_frame = frame;
        });

        // Same frame as the previous move (`seeking_frame` unchanged): skip the frame show.
        if previous != frame {
            if let Some(frame) = frame {
                // Show the named frame now from held data (media run, `pin_index`, `pin_scrub`),
                // else its nearest held frame while the stream catches up; nothing is decoded and
                // nothing is installed over the media (`show_the_frame_of_the_file`).
                let _ = show_the_frame_of_the_file(frame);
            }
        }
        render_layered_preview(hwnd);
        return true;
    }

    update_pin_transport(|transport| transport.seeking = pin_seconds_at(transport, share));
    render_layered_preview(hwnd);
    true
}

/// Left release on the transport bar (`(x, y)` client px): answers whether the bar owned it.
/// CONTRACT: `false` without touching the pointer unless a press armed `transport.pressed`,
/// `transport.seeking` or `fps.seeking`. Armed: releases capture via `window`; a still-on button
/// acts (Play toggles playback -- `toggle_the_picture_playback` when `controllable`, else
/// `toggle_pinned_playback`; Volume/Fps toggle popups; Seek acts on nothing here), animated seek
/// runs the frame settle, film seek calls `seek_pinned_playback`; repaint, return true.
pub(super) unsafe fn pinned_transport_release(
    hwnd: HWND,
    x: i32,
    y: i32,
    window: &dyn PinWindow,
) -> bool {
    let (part, seeking, seeking_frame, transport) = {
        // INVARIANT: a declining arm never touches the pointer. `pinned_release` asks this arm
        // after volume/FPS and before the audio and caption arms; calling `ReleaseCapture` here
        // would re-enter `pin_capture_lost` via `WM_CAPTURECHANGED` and drop their armed state
        // before they read it. Only the owning arm releases; `release_pin_capture` is the last resort.
        let Some(mut pinned) = pin_state() else {
            return false;
        };
        let Some(pin) = pinned.pin_mut() else {
            return false;
        };

        let part = pin.transport.pressed.take();
        let seeking = pin.transport.seeking;
        let seeking_frame = pin.fps.seeking;
        (part, seeking, seeking_frame, pin.transport)
    };

    if part.is_none() && seeking.is_none() && seeking_frame.is_none() {
        return false;
    }

    // Release through `PinWindow`, not bare `ReleaseCapture`, so tests can stand in the
    // `WM_CAPTURECHANGED` re-entrancy; on Win32 `window.release_capture` calls
    // `pin_geometry.rs::release_pin_capture` (`ReleaseCapture` iff `GetCapture() == hwnd`).
    release_the_pointer(window, hwnd.0 as isize);

    if let Some(part) = part {
        // Click-in-place: the button acts only if the release is still over it (same rule as
        // caption buttons in `pinned_release` and card controls).
        let still_on_it = pinned_transport_geometry()
            .map(|bar| {
                y >= bar.top
                    && pin_chrome::transport_part_at(bar.shape(), x, y - bar.top) == Some(part)
            })
            .unwrap_or(false);

        if still_on_it {
            // `PinnedPreview::transport_controllable` is a bar property, not a part property:
            // true for a picture that plays (app-owned hold), false for a film (player pause).
            let controllable = pinned_transport_geometry()
                .map(|bar| bar.controllable)
                .unwrap_or(false);
            match part {
                pin_chrome::TransportPart::Play => {
                    if controllable {
                        toggle_the_picture_playback();
                    } else if let Some((path, content, _, _)) = pinned_playback_state() {
                        toggle_pinned_playback(&path, content, transport);
                    }
                }
                pin_chrome::TransportPart::Volume => toggle_pin_volume(hwnd),
                pin_chrome::TransportPart::Fps => toggle_pin_fps(hwnd),
                pin_chrome::TransportPart::Seek => {}
            }
        }

        update_pin_transport(|transport| transport.pressed = None);
        render_layered_preview(hwnd);
        return true;
    }

    // Animated scrub end: clear `fps.seeking`/`seeking_frame` (and the popup drag freeze if
    // `fps.open`), release the picture hold, and when `pin_frame_share(share)` still resolves
    // call `settle_the_picture_on(frame)` (drops `shown_for_the_hand`, moves the playhead to the
    // run's nearest frame; no decode, nothing installed). Film seek (following branch):
    // `seek_pinned_playback` -- FFmpeg route ends/begins the player once here; the outgoing
    // player ends at once when a `FreezeRoad::Dc` still covers the band
    // (`pin_film_thumbnail.rs::stand_the_outgoing_picture_from_its_dc`), else it is retired when
    // the replacement takes over (`relaunch_pinned_player`); mpv seeks in place when its IPC
    // write lands, NativeVideo seeks in place. The press listed nothing; the film played under
    // the hand.
    if let Some(share) = seeking_frame {
        let aim = pin_frame_share(share);
        update_pin_fps(|fps| {
            fps.seeking = None;
            fps.seeking_frame = None;
            if fps.open {
                fps.dragging = false;
                fps.held = None;
            }
        });
        hold_the_picture_on_its_frame(false);
        if let Some(frame) = aim {
            // `settle_the_picture_on`: drops `shown_for_the_hand` and puts the playhead on the run's
            // nearest frame to `frame`; nothing decoded, nothing installed.
            settle_the_picture_on(frame);
        }
        render_layered_preview(hwnd);
        return true;
    }

    if let Some(seconds) = seeking {
        // GOTCHA: `release_the_pointer` above re-enters `pin_capture_lost`, which clears
        // `transport.seeking`; restore the aim for `MediaType::Video` before painting/seeking or
        // the bar flashes the player's stale clock until relaunch rebases it.
        // `PinTransport::begun`/`sought` clear `seeking` again once the seek lands.
        if current_media_type() == Some(MediaType::Video) {
            update_pin_transport(|transport| transport.seeking = Some(seconds));
        }

        if let Some((path, content, _, _)) = pinned_playback_state() {
            // `seek_pinned_playback`: FFmpeg route (and an mpv whose IPC write fails) relaunches
            // here; the outgoing player ends at once when a `FreezeRoad::Dc` still covers the band
            // (`pin_film_thumbnail.rs::stand_the_outgoing_picture_from_its_dc`), else it is retired
            // when the replacement takes over (`relaunch_pinned_player`); mpv normally seeks in
            // place (`mpv_ipc::seek_absolute`) and NativeVideo seeks in place (`video_player::seek`).
            seek_pinned_playback(&path, content, seconds);
        }
    }

    render_layered_preview(hwnd);
    true
}

/// Volume popup box for the installed pin: `Some` while `PinVolume::open` and
/// `pinned_volume_panel(pin)` returns a panel, else `None`.
/// CONTRACT: single answer shared by paint (`paint.rs` `paint.volume_popup`) and hit tests
/// (`pinned_volume_press`/`pinned_volume_drag`), so the panel drawn is the panel answered.
/// Panel hangs off `pinned_volume_button` (transport strip Volume box when `pin.transport_bar`,
/// else sound card Volume box via `pinned_audio_volume_button`) through
/// `pin_chrome::volume_popup_from_button`. Locks `PIN_STATE`; do not call while holding it (use
/// `pinned_volume_panel(pin)`).
pub(super) fn pinned_volume_geometry() -> Option<pin_chrome::VolumePopup> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;

    pin.volume.open.then(|| pinned_volume_panel(pin)).flatten()
}

/// Popup box for `pin`'s volume button: `pinned_volume_button(pin)` ->
/// `pin_chrome::volume_popup_from_button`.
/// CONTRACT: takes the pin because callers already hold it under `PIN_STATE` -- `refresh_pin_volume`
/// (tick), `publish_pin_volume_region`, `pin_chrome_strips::the_strips_state`; `pinned_volume_geometry`
/// wraps the installed pin. Measuring the pin under the hand keeps a popup from closing against
/// another pin's geometry.
pub(super) fn pinned_volume_panel(pin: &PinnedPreview) -> Option<pin_chrome::VolumePopup> {
    // GOTCHA: while dragging return `PinVolume::held`; a chrome/card re-layout under the hand must
    // not move the groove out from under the knob.
    if pin.volume.dragging {
        return pin.volume.held;
    }

    let (width, _) = pin.window_size();
    Some(pin_chrome::volume_popup_from_button(
        pinned_volume_button(pin)?,
        width,
        pin.dpi,
    ))
}

/// Volume button box in window client px: transport strip's `TransportLayout::volume` when
/// `pin.transport_bar`, else the sound card's Volume control (`pinned_audio_volume_button`).
/// `None` when collapsed or `pin.transport_animated` (animated bar carries an FPS button instead,
/// `transport_layout`), or when no button exists for the kind.
/// WHY the button as well as the panel: the wheel over it turns the level and the popup stays
/// open while the pointer is on it (`crate::app::seam::PIN_VOLUME_REGION`,
/// `pin_chrome_layout.rs::refresh_pin_volume`).
pub(super) fn pinned_volume_button(pin: &PinnedPreview) -> Option<RECT> {
    // Collapsed pins and pictures that play have no volume control: an animated bar's far end is
    // the FPS button (`transport_layout`) and an animated file has no sound to level.
    if pin.collapsed || pin.transport_animated {
        return None;
    }

    if pin.transport_bar {
        let (width, height) = pin.window_size();
        let band = pinned_transport_height(pin.dpi, true);
        let strip_top = (height - band).max(0);
        let in_strip = pin_chrome::BarShape {
            width,
            height: band,
            dpi: pin.dpi,
            interactive: true,
            animated: false,
            controllable: false,
            clock: pin_chrome::clock_width(pin_duration(&pin.transport), pin.dpi),
        }
        .layout()
        .volume;
        Some(RECT {
            top: in_strip.top + strip_top,
            bottom: in_strip.bottom + strip_top,
            ..in_strip
        })
    } else {
        pinned_audio_volume_button(pin)
    }
}

/// Publish `crate::app::seam::PIN_VOLUME_REGION`: screen-space union of the volume button and,
/// while open, its panel (window client box mapped through `pin.window_box()`); `None` when no
/// pin, no volume button, or open with no panel. Also clears for `pin = None`.
/// WHY published from the pin holder: the wheel hook (`src/shell/wheel_input.rs::wheel_hook_proc`)
/// reads the region without `PIN_STATE`; blocking on that lock would stall every wheel message on
/// the desktop, and a try-lock fallback drops notches to Explorer.
/// Callers: `refresh_pin_chrome` (tick), `pin_window::install` (pin comes up),
/// `set_pin_volume_open` (panel opens/closes); `clear_pin_volume_region` on pin end.
pub(super) fn publish_pin_volume_region(pin: Option<&PinnedPreview>) {
    let region = pin.and_then(|pin| {
        let button = pinned_volume_button(pin)?;
        let panel = if pin.volume.open {
            pinned_volume_panel(pin)?.panel
        } else {
            button
        };
        let window = pin.window_box();
        Some((
            window.0 + button.left.min(panel.left),
            window.1 + button.top.min(panel.top),
            window.0 + button.right.max(panel.right),
            window.1 + button.bottom.max(panel.bottom),
        ))
    });

    crate::app::seam::PIN_VOLUME_REGION.publish(region);
}

/// Clear `crate::app::seam::PIN_VOLUME_REGION` (pin ended/stood down; see `publish_pin_volume_region`).
pub(super) fn clear_pin_volume_region() {
    crate::app::seam::PIN_VOLUME_REGION.publish(None);
}

/// Publish `crate::app::seam::PIN_FPS_REGION`: screen-space union of the FPS button
/// (`pinned_fps_button`) and, while `pin.fps.open`, its panel (`pinned_fps_panel`); `None` when
/// no pin/button or open with no panel.
/// Same no-lock rule and callers as `publish_pin_volume_region`. The hook checks this region
/// before `PIN_ZOOM_REGION` so a notch over the pace panel is never a zoom
/// (`src/shell/wheel_input.rs::wheel_hook_proc`).
pub(super) fn publish_pin_fps_region(pin: Option<&PinnedPreview>) {
    let region = pin.and_then(|pin| {
        let button = pinned_fps_button(pin)?;
        let panel = if pin.fps.open {
            pinned_fps_panel(pin)?.panel
        } else {
            button
        };
        let window = pin.window_box();
        Some((
            window.0 + button.left.min(panel.left),
            window.1 + button.top.min(panel.top),
            window.0 + button.right.max(panel.right),
            window.1 + button.bottom.max(panel.bottom),
        ))
    });

    crate::app::seam::PIN_FPS_REGION.publish(region);
}

/// Clear `crate::app::seam::PIN_FPS_REGION` (pin ended/stood down; see `publish_pin_fps_region`).
pub(super) fn clear_pin_fps_region() {
    crate::app::seam::PIN_FPS_REGION.publish(None);
}

/// Test-only helper: popup box for a sound pin's card Volume button
/// (`pinned_audio_volume_button` -> `pin_chrome::volume_popup_from_button`), window client px.
/// Production path is `pinned_volume_panel` -> `pinned_volume_button` -> `pinned_audio_volume_button`;
/// this duplicate keeps the expectation asserted in `tests/pin_cards.rs`.
#[cfg(test)]
pub(super) fn pinned_audio_volume_popup(pin: &PinnedPreview) -> Option<pin_chrome::VolumePopup> {
    let (width, _) = pin.window_size();
    Some(pin_chrome::volume_popup_from_button(
        pinned_audio_volume_button(pin)?,
        width,
        pin.dpi,
    ))
}

/// Sound card's Volume control box in window client px: `audio_preview::control_box` at the card's
/// drawn options (`pinned_audio_options`), shifted down by the media band top
/// (`pinned_media_band_rows`); `None` when the pin is not showing an audio card
/// (`pin_shows_an_audio_card`).
fn pinned_audio_volume_button(pin: &PinnedPreview) -> Option<RECT> {
    if !pin_shows_an_audio_card(pin) {
        return None;
    }

    let (top, _) = pinned_media_band_rows(pin);

    // Recompute from the card's own layout (`audio_preview::control_box`) with the options the
    // card was drawn with (`pinned_audio_options`, from `pin.audio_scale`), not the current
    // config: a popup must hang off the button as drawn even after Audio Scaling changed.
    // Box is card-local + media band top (`pinned_media_band_rows`).
    let button = audio_preview::control_box(
        CardControl::Volume,
        (pin.content.2 - pin.content.0).max(1) as u32,
        pin.dpi,
        pinned_audio_options(pin),
        true,
    )?;

    Some(RECT {
        top: button.top + top,
        ..button
    })
}

/// `PinVolume::dragging` for the installed pin; `false` with no pin or poisoned `PIN_STATE`.
pub(super) fn pin_volume_dragging() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.volume.dragging))
        .unwrap_or(false)
}

/// Left press on the installed pin's volume popup (`(x, y)` client px): `true` iff
/// `pinned_volume_geometry()` is `Some` and the point is inside `popup.panel`.
/// CONTRACT: on hit takes capture, sets `PinVolume::dragging`/`held = Some(popup)`, computes
/// `level = round(volume_share_at(y, popup.track) * 100)` (`volume_share_at` clamps 0..1), calls
/// `set_pin_volume(level)` (level updates immediately; live-take players are told via `pending` /
/// `flush_pin_volume_level`, other routes settle at release), repaints.
/// WHY panel-wide target: the groove is narrow (`VOLUME_TRACK_WIDTH`, logical px scaled by DPI
/// and popup scale); a few px off it is still aiming the level.
/// ORDER: `press_the_pin` calls `a_documents_press`, then `pinned_volume_press`, then
/// `pinned_press_on`; inside `pinned_press_on` it follows the frame-edge and `pinned_fps_press`
/// arms. A hit here floats over the media and must not fall through to carry/seek.
pub(super) unsafe fn pinned_volume_press(hwnd: HWND, x: i32, y: i32) -> bool {
    let Some(popup) = pinned_volume_geometry() else {
        return false;
    };

    if x < popup.panel.left
        || x >= popup.panel.right
        || y < popup.panel.top
        || y >= popup.panel.bottom
    {
        return false;
    }

    let _ = SetCapture(hwnd);
    with_pin(|pin| {
        pin.volume.dragging = true;
        pin.volume.held = Some(popup);
    });
    // No player I/O on the press: `set_pin_volume` updates `PinVolume::level`, marks `pending`
    // only when `pin_level_is_immediate()` (NativeVideo, engine audio, mpv route, running ffplay
    // mixer; flushed next tick by `flush_pin_volume_level`) and drops any wheel glide. Other
    // routes settle at release (`settle_pin_volume`); a held FFmpeg film keeps the level owed to
    // its next player (`PinLevelSettling::OwedToTheNextPlayer`).
    let level = (pin_chrome::volume_share_at(y, popup.track) * 100.0).round() as u32;
    note_playback_trace!(
        "volume press y {} level {} track {}..{}",
        y,
        level,
        popup.track.top,
        popup.track.bottom
    );
    set_pin_volume(level);
    render_layered_preview(hwnd);
    true
}

/// `WM_MOUSEMOVE` while the volume knob is held (`pin_volume_dragging`; `false` otherwise).
/// CONTRACT: same level math as the press, from the frozen popup (`pinned_volume_geometry` ->
/// `PinVolume::held`); logs a trace only when `pin_volume_level()` changed; calls `set_pin_volume`
/// (live-take players follow via `pending`/`flush_pin_volume_level`) and repaints.
pub(super) unsafe fn pinned_volume_drag(hwnd: HWND, y: i32) -> bool {
    if !pin_volume_dragging() {
        return false;
    }
    let Some(popup) = pinned_volume_geometry() else {
        return false;
    };

    let level = (pin_chrome::volume_share_at(y, popup.track) * 100.0).round() as u32;
    if pin_volume_level() != Some(level) {
        note_playback_trace!("volume drag y {} level {}", y, level);
    }
    set_pin_volume(level);
    render_layered_preview(hwnd);
    true
}

/// Left release on the volume knob: answers whether this arm owned the release.
/// CONTRACT: clears `PinVolume::dragging`/`held`; remains `false` without touching the pointer
/// when no drag was held. Held: releases capture via `window`, calls `settle_pin_volume` (flush
/// pending level, save remembered level, per-kind settle: NativeVideo `video_player::set_volume`,
/// mpv re-assert, other Video `pin_level_settled_by`, Audio engine or `PIN_AUDIO_VOLUME` next tick)
/// and repaints. No player relaunch on this path.
pub(super) unsafe fn pinned_volume_release(hwnd: HWND, window: &dyn PinWindow) -> bool {
    let dragging = {
        // INVARIANT (same as transport arm): declining never touches the pointer; `pinned_release`
        // asks this arm before the FPS, transport, card and caption arms, which may still own the
        // press (playlist release and menu hand-off run earlier).
        let Some(mut pinned) = pin_state() else {
            return false;
        };
        let Some(pin) = pinned.pin_mut() else {
            return false;
        };

        let dragging = pin.volume.dragging;
        pin.volume.dragging = false;
        pin.volume.held = None;
        dragging
    };

    if !dragging {
        // Drag state already cleared between press and release (capture lost ->
        // `pin_capture_lost` clears `volume.dragging`/`held`; `set_pin_volume_open(false)` does
        // too). Nothing armed here, so no capture for this arm to give back.
        return false;
    }

    // Release through `PinWindow`, not bare `ReleaseCapture`, so tests can stand in the
    // `WM_CAPTURECHANGED` re-entrancy; on Win32 `window.release_capture` calls
    // `pin_geometry.rs::release_pin_capture` (`ReleaseCapture` iff `GetCapture() == hwnd`).
    release_the_pointer(window, hwnd.0 as isize);
    settle_pin_volume();
    render_layered_preview(hwnd);
    true
}

/// Whether `(x, y)` (client px) maps to `TransportPart::Fps` on the installed pin's bar; `false`
/// when no bar/collapsed or not animated. Ignores `BarShape::wanted` -- `pinned_press_on` uses it
/// to keep a press on the FPS button from closing the popup.
pub(super) fn pin_point_is_fps_button(x: i32, y: i32) -> bool {
    pinned_transport_geometry().is_some_and(|bar| {
        y >= bar.top
            && pin_chrome::transport_part_at(bar.shape(), x, y - bar.top)
                == Some(pin_chrome::TransportPart::Fps)
    })
}

/// FPS panel box for the installed pin: `Some` while `PinFps::open` and `pinned_fps_panel(pin)`
/// returns a panel, else `None` (mirrors `pinned_volume_geometry`).
/// CONTRACT: single answer shared by paint (`paint.rs` `paint.fps_popup`) and hit tests
/// (`pinned_fps_press`/`pinned_fps_drag`), so the panel drawn is the panel answered. The
/// `PinFps::open` gate is what keeps a press in the invisible panel box above the FPS button from
/// capturing the pointer and changing the pace while the popup is closed; the button's own toggle
/// (`pinned_transport_release` -> `toggle_pin_fps`) never goes through this box.
/// XREF: panel placed by `pin_chrome::fps_popup_from_button` (same base panel as
/// `volume_popup_from_button` plus the FPS readout top inset).
pub(super) fn pinned_fps_geometry() -> Option<pin_chrome::VolumePopup> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;

    pin.fps.open.then(|| pinned_fps_panel(pin)).flatten()
}

/// FPS popup geometry for the pin in hand: the drag-held box while `PinFps::dragging`, else the
/// panel laid out above `pinned_fps_button` by `pin_chrome::fps_popup_from_button` (see
/// `pinned_fps_geometry`).
/// CONTRACT: does not check `PinFps::open`; callers gate on open where it matters
/// (`pinned_fps_geometry` for paint and hit tests, `publish_pin_fps_region`,
/// `pin_chrome_strips::the_strips_state`).
pub(super) fn pinned_fps_panel(pin: &PinnedPreview) -> Option<pin_chrome::VolumePopup> {
    // GOTCHA: while dragging, keep the box the drag began on (`PinFps::held`); a chrome/card
    // re-layout under the hand would otherwise move the groove out from under the knob.
    if pin.fps.dragging {
        return pin.fps.held;
    }
    let (width, _) = pin.window_size();
    Some(pin_chrome::fps_popup_from_button(
        pinned_fps_button(pin)?,
        width,
        pin.dpi,
    ))
}

/// FPS button box in window coordinates, or `None` when collapsed or `!transport_animated`.
/// UNIT: physical px, window client space; `BarShape` strip layout shifted down by
/// `strip_top = (height - pinned_transport_height(dpi, true)).max(0)`.
pub(super) fn pinned_fps_button(pin: &PinnedPreview) -> Option<RECT> {
    if pin.collapsed || !pin.transport_animated {
        return None;
    }
    let (width, height) = pin.window_size();
    let band = pinned_transport_height(pin.dpi, true);
    let strip_top = (height - band).max(0);
    let in_strip = pin_chrome::BarShape {
        width,
        height: band,
        dpi: pin.dpi,
        interactive: false,
        animated: true,
        // GOTCHA: `BarShape::layout` reserves the start button for `interactive || controllable`;
        // an animated pin's hold is `transport_controllable`, so pass it or this fps box drifts
        // from the painted bar (`TransportState::controllable`).
        controllable: pin.transport_controllable,
        clock: pin_chrome::clock_width(pin_duration(&pin.transport), pin.dpi),
    }
    .layout()
    .fps;
    Some(RECT {
        top: in_strip.top + strip_top,
        bottom: in_strip.bottom + strip_top,
        ..in_strip
    })
}

/// Whether the FPS knob drag is held; `false` with no pin or a poisoned lock.
pub(super) fn pin_fps_dragging() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.fps.dragging))
        .unwrap_or(false)
}

/// Reset the pinned picture's pace to the file's own (`PinFps::detected`): the second press of a
/// double-click on the pace slider (`pinned_fps_press`).
///
/// Clears `PinFps::wanted` and `PinFps::target` to `None`, re-bases `PinFps::applied` on `pace()`
/// in wheel units, clears `AnimationPlayback::wanted` and sets `media.last_frame_time` to now to
/// rebase the frame clock (a long drag/wheel would otherwise make the loop catch up a burst of
/// frames in one tick). `PinFps::open` is untouched: the panel stays up.
pub(super) unsafe fn reset_pin_fps(hwnd: HWND) {
    let mut pace = None;
    with_pin(|pin| {
        pin.fps.wanted = None;
        pin.fps.target = None;
        let detected = pin.fps.pace();
        pin.fps.applied = i64::from(detected) * WHEEL_FPS_UNITS_PER_FRAME;
        pace = Some(detected);
    });

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(media) = media.as_mut() {
            if media.media_type.is_animation() {
                media.animation.wanted = None;
                media.last_frame_time = Instant::now();
            }
        }
    }

    note_playback_trace!("fps reset {}", pace.unwrap_or(0));
    render_layered_preview(hwnd);
}

/// Left press on the FPS popup: hit-tests `popup.panel` as `pinned_fps_geometry()` answers it
/// (`None` while `PinFps::open` is false, so a press over the closed popup's box falls through to
/// the other pin arms); a pair (`double_click`) resets the pace via
/// `reset_pin_fps` (no capture, no drag); otherwise captures, sets `PinFps::dragging` and
/// `PinFps::held`, and applies
/// `set_pin_fps(pin_chrome::fps_at(y, popup.track, current_animated_fps_max()))`.
///
/// CONTRACT: `double_click` is the caller's `pin_double_click_press` answer; asking again here would
/// overwrite `PinnedPreview::last_press` and no pair could ever form (see `pinned_press_on`).
pub(super) unsafe fn pinned_fps_press(hwnd: HWND, x: i32, y: i32, double_click: bool) -> bool {
    let Some(popup) = pinned_fps_geometry() else {
        return false;
    };
    if x < popup.panel.left
        || x >= popup.panel.right
        || y < popup.panel.top
        || y >= popup.panel.bottom
    {
        return false;
    }

    if double_click {
        reset_pin_fps(hwnd);
        return true;
    }

    let _ = SetCapture(hwnd);
    with_pin(|pin| {
        pin.fps.dragging = true;
        pin.fps.held = Some(popup);
    });
    let pace = pin_chrome::fps_at(y, popup.track, current_animated_fps_max());
    set_pin_fps(pace);
    render_layered_preview(hwnd);
    true
}

/// Carry a drag of the FPS knob: declines unless `pin_fps_dragging` holds; UNIT: pace from
/// `pin_chrome::fps_at(y, popup.track, current_animated_fps_max())` (1..=max, bottom 1, top max),
/// applied through `set_pin_fps`; trace logged only when the pace changed.
pub(super) unsafe fn pinned_fps_drag(hwnd: HWND, y: i32) -> bool {
    if !pin_fps_dragging() {
        return false;
    }
    let Some(popup) = pinned_fps_geometry() else {
        return false;
    };
    let pace = pin_chrome::fps_at(y, popup.track, current_animated_fps_max());
    if pin_fps_pace() != Some(pace) {
        note_playback_trace!("fps drag {} pace {}", y, pace);
    }
    set_pin_fps(pace);
    render_layered_preview(hwnd);
    true
}

/// Release on the FPS popup: clears `PinFps::dragging`/`PinFps::held` and gives the pointer back
/// through `window`; declines without touching the pointer unless a drag was held. No settle: the
/// pace was applied live by `set_pin_fps`.
pub(super) unsafe fn pinned_fps_release(hwnd: HWND, window: &dyn PinWindow) -> bool {
    let dragging = {
        let Some(mut pinned) = pin_state() else {
            return false;
        };
        let Some(pin) = pinned.pin_mut() else {
            return false;
        };
        let dragging = pin.fps.dragging;
        pin.fps.dragging = false;
        pin.fps.held = None;
        dragging
    };
    if !dragging {
        return false;
    }

    release_the_pointer(window, hwnd.0 as isize);
    render_layered_preview(hwnd);
    true
}

/// Put a hand-asked pace onto the pin and the picture: clamps to `1..=current_animated_fps_max()`,
/// sets `PinFps::wanted = Some(pace)`, clears `PinFps::target` (no wheel glide) and re-bases
/// `PinFps::applied` in wheel units; for an animation also sets `AnimationPlayback::wanted` so frame
/// delays scale by `detected / wanted` (see `AnimationPlayback::delay_scale`).
pub(super) fn set_pin_fps(pace: u32) {
    let pace = pace.clamp(1, current_animated_fps_max());
    with_pin(|pin| {
        pin.fps.wanted = Some(pace);
        // A press or drag is a pace in hand: played at once, no wheel glide left over (`target`
        // cleared, `applied` re-based in wheel units; see `ramp_pin_fps`, `fps_wheel_base_units`).
        pin.fps.target = None;
        pin.fps.applied = i64::from(pace) * WHEEL_FPS_UNITS_PER_FRAME;
    });
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(media) = media.as_mut() {
            if media.media_type.is_animation() {
                media.animation.wanted = Some(pace);
            }
        }
    }
}

/// Toggle the FPS popup (`PinFps::open`; read as `false` with no pin) through `set_pin_fps_open`;
/// called from the FPS button's release arm (`pinned_transport_release`).
pub(super) unsafe fn toggle_pin_fps(hwnd: HWND) {
    let open = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.fps.open))
        .unwrap_or(false);
    set_pin_fps_open(hwnd, !open);
}

/// Close the FPS popup (`PinFps::open = false`, clears `dragging`/`held`); returns whether it was
/// open, which is whether the caller owes a repaint (see `pinned_press_on`).
pub(super) fn close_pin_fps() -> bool {
    let mut closed = false;
    if let Some(mut pinned) = pin_state() {
        if let Some(pin) = pinned.pin_mut() {
            closed = pin.fps.open;
            pin.fps.open = false;
            pin.fps.dragging = false;
            pin.fps.held = None;
        }
    }
    closed
}

unsafe fn set_pin_fps_open(hwnd: HWND, open: bool) {
    {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        if pin.fps.open == open {
            return;
        }

        pin.fps.open = open;
        if !open {
            pin.fps.dragging = false;
            pin.fps.held = None;
        }
        // WHY: the wheel hook reads `PIN_FPS_REGION` without this lock, so publish the panel's box
        // while the pin is still held and before the next notch can arrive (see
        // `publish_pin_fps_region`).
        publish_pin_fps_region(Some(pin));
    }

    if open {
        raise_pinned_window(hwnd);
    }
    render_layered_preview(hwnd);
}

/// Toggle the volume popup (`PinVolume::open`; read as `false` with no pin) through
/// `set_pin_volume_open`; called from the volume button's release arms (`pinned_transport_release`,
/// `pinned_audio_control_release`).
///
/// WHY raising: the panel floats over the media, and an FFmpeg-played video is another window
/// asserted over the pin's band, so opening raises the pin (`raise_pinned_window`). While the popup
/// is open the tick's player raise is held off (`pin_volume_open`); closing needs nothing, since the
/// pin's window is transparent where it paints nothing and the next tick puts the player in front
/// again. For a sound the panel floats over this app's own card, so raising is harmless rather than
/// necessary — hence no kind check here (see `pinned_volume_panel`).
pub(super) unsafe fn toggle_pin_volume(hwnd: HWND) {
    let open = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.volume.open))
        .unwrap_or(false);
    set_pin_volume_open(hwnd, !open);
}

/// Open the FPS popup if not already open: what a wheel notch over the FPS button does before the
/// pace moves, so the slider being turned is on screen (see `take_pin_fps_delta`).
pub(super) unsafe fn open_pin_fps(hwnd: HWND) {
    set_pin_fps_open(hwnd, true);
}

/// Open the volume popup if not already open: what a wheel notch over the volume button does
/// before the level moves, so the slider being turned is on screen (see `take_pin_volume_delta`).
pub(super) unsafe fn open_pin_volume(hwnd: HWND) {
    set_pin_volume_open(hwnd, true);
}

unsafe fn set_pin_volume_open(hwnd: HWND, open: bool) {
    {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        if pin.volume.open == open {
            return;
        }

        pin.volume.open = open;
        if !open {
            pin.volume.dragging = false;
            pin.volume.held = None;
        }
        // WHY: the wheel hook reads `PIN_VOLUME_REGION` without this lock, so publish the panel's box
        // while the pin is still held and before the next notch can arrive (see
        // `publish_pin_volume_region`).
        publish_pin_volume_region(Some(pin));
    }

    if open {
        raise_pinned_window(hwnd);
    }

    // GOTCHA: a sound's card is a media frame, not chrome — its volume button is a card pixel, so a
    // popup open/close only shows if `AUDIO_CARD_DIRTY` makes the card repaint; repainting the window
    // alone would redraw the cached card with the old button (see `set_pin_volume`).
    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
    render_layered_preview(hwnd);
}

/// Raise the pin above the player window standing in its media band, without activation and
/// without moving it: the tick's player order asked the other way round while a popup is open.
///
/// CONTRACT: a pin that does not hold the front (`pin_holds_the_front`) is never raised — it holds
/// no topmost band, and raising it would put it over whatever the user is working in; instead
/// `put_player_under_the_pin` moves the film directly below it and the pair keeps the place the
/// user's clicks gave it. Otherwise places the pair topmost through
/// `pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST)` and re-asserts `hwnd`'s remembered
/// box with `SWP_NOZORDER | SWP_NOACTIVATE`.
pub(super) unsafe fn raise_pinned_window(hwnd: HWND) {
    if !pin_holds_the_front() {
        put_player_under_the_pin();
        return;
    }

    if let Some((window, width, height)) = pinned_window_box() {
        // ORDER: place the pair (a film host that owns the chrome, then the pin) in the topmost band
        // first so the picture is raised with the chrome; then re-assert `hwnd`'s box without a
        // z-order change (`SWP_NOZORDER | SWP_NOACTIVATE`). See
        // `pin_film_host::place_the_pin_in_the_band`.
        pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST);
        let _ = SetWindowPos(
            hwnd,
            HWND::default(),
            window.0,
            window.1,
            width,
            height,
            SWP_NOZORDER | SWP_NOACTIVATE,
        );
    }
}

/// Whether a press on a pinned window is the second of a double-click; records every press in
/// `PinnedPreview::last_press` for the next press to be read against.
///
/// A pair is two presses within Windows' own time and pointer-wander box, read live from the mouse
/// settings (see `within_double_click`), because the pin's window class lacks `CS_DBLCLKS` and
/// cannot gain it: that style swallows the second `WM_LBUTTONDOWN` of every double press, and two
/// presses on a caption button must stay two commands (see `PinnedPreview::last_press`).
///
/// GOTCHA: only a press that reaches `pinned_press_on` is recorded — an `a_documents_press` or
/// `pinned_volume_press` answer in `press_the_pin` skips it. `double_click` is then passed to
/// `pinned_fps_press`, `pin_playlist::press` and the content arm; caption buttons and the other
/// arms ignore it so two clicks stay two commands.
pub(super) fn pin_double_click_press(x: i32, y: i32) -> bool {
    let now = Instant::now();

    let Some(mut pinned) = pin_state() else {
        return false;
    };
    let Some(pin) = pinned.pin_mut() else {
        return false;
    };

    let double = pin
        .last_press
        .is_some_and(|(then, at)| within_double_click(then, at, now, (x, y)));
    pin.last_press = Some((now, (x, y)));

    double
}

/// Windows' own double-click rule for two presses: `now - then <= GetDoubleClickTime()` and
/// `|point - at| <= SM_CXDOUBLECLK / 2` / `SM_CYDOUBLECLK / 2` per axis.
///
/// UNIT: time ms; `at`/`point` in the same px space; both limits read live from the mouse settings
/// so a pin double-click means what an Explorer one behind it means. Callers:
/// `pin_double_click_press`, `text_selection::begin_text_selection`,
/// `text_find::press_the_field`.
pub(super) fn within_double_click(
    then: Instant,
    at: (i32, i32),
    now: Instant,
    point: (i32, i32),
) -> bool {
    let (reach_x, reach_y) = unsafe {
        (
            GetSystemMetrics(SM_CXDOUBLECLK) / 2,
            GetSystemMetrics(SM_CYDOUBLECLK) / 2,
        )
    };

    now.duration_since(then) <= Duration::from_millis(u64::from(unsafe { GetDoubleClickTime() }))
        && (point.0 - at.0).abs() <= reach_x
        && (point.1 - at.1).abs() <= reach_y
}

/// Left press on the media when the wheel has a picture inside its window: takes the pointer for a
/// pan of the picture rather than a move of the window; `true` iff a pan was begun.
///
/// CONTRACT: qualifies only when the pin has a `PinZoom` whose `PinZoom::picture_box(size)` differs
/// from the whole client box `(0, 0, size.0, size.1)` — a picture that fills its window has nowhere
/// to be carried, so the press stays the window's handle (see `press_carries_the_pin`). Pan is read
/// here as the drag's `from`, not accumulated in `begin_pin_drag`: measuring from where the hand
/// took hold is the same answer however many moves it is asked in.
///
/// WHY `PinWindow`: the decision is the pin's, the pointer and capture are the machine's, so a test
/// can stand a recorder behind the trait (same reason as `begin_pin_drag`).
pub(super) fn begin_pin_pan(hwnd: HWND, window: &dyn PinWindow) -> bool {
    let pan = pin_state().and_then(|pinned| {
        let pin = pinned.pin()?;
        let zoom = pin.zoom?;
        let size = pin.window_size();

        (zoom.picture_box(size) != (0, 0, size.0, size.1)).then_some(zoom.pan)
    });

    let Some(pan) = pan else {
        return false;
    };

    begin_pin_drag(hwnd, window, PinDragAction::Pan { from: pan }, true);
    true
}

/// Left press that would carry the pin: begins a `PinDragAction::Move` drag, or — when the press is
/// the second of a pair and `pin_double_click_center` is on — puts the pin in the middle of its
/// screen with no drag begun and no capture taken.
///
/// CONTRACT: pair handling is `ask_pin(PinCommand::ResetSize)` when `pin_double_click_reset_size`
/// is on (the loop runs `reset_pinned_size`, which resets size and centres), else
/// `centre_pinned_window` directly (centres only). `pin_double_click_center` gates both;
/// `pin_double_click_reset_size` is read only inside it. Nothing is taken hold of for a pair: the
/// first press's drag was released where it began, and a drag begun here would let the next move
/// carry the window back there.
unsafe fn press_carries_the_pin(hwnd: HWND, double_click: bool, window: &dyn PinWindow) {
    if double_click && pin_double_click_center() {
        // WHY: a size is what the media is laid out at, not a place it is carried to, so the reset
        // goes through the loop — `reset_pinned_size` reads the pin's facts, measures the file off
        // the pin lock and decides the box, then answers `PreviewMessage::PinBox`, the same road the
        // maximize command asks its box on.
        if pin_double_click_reset_size() {
            ask_pin(PinCommand::ResetSize);
            return;
        }

        centre_pinned_window(hwnd);
        return;
    }

    begin_pin_drag(hwnd, window, PinDragAction::Move, true);
}

/// Left press on the pin's own window, answering whether it was the pin's to act on: dispatch in
/// hit-test order, first match wins.
///
/// ORDER: `pin_double_click_press` records the press and yields `double_click`;
/// `pinned_caption_geometry` (`None` when no pin or collapsed -> `false`); on a framed window the
/// frame edge (`pin_resize_edge` over live `pin_film_thumbnail::client_size(hwnd)`, falling back to
/// `PinnedPreview::resize_edge` -> `PinDragAction::Resize`); `pinned_fps_press`; then
/// `pinned_volume_press`; close either popup on a press not on its button; `pinned_menu_press` in
/// screen space (`client_to_screen`), which consumes every press while a menu is up and closes it
/// outside the panel; `pin_playlist::press`, then `pin_playlist::blur_the_search` on any later
/// press; the caption band `y < caption.height` (`text_caret::unfocus_page`, then
/// `caption_button_at` when `caption.wanted` arms `pin.pressed` + capture, else
/// `press_carries_the_pin`); `pinned_transport_press`; `pinned_audio_control_press`;
/// `f3d_player::press_the_models_band`; and finally, only when `pinned_content_is_the_pins`
/// (`false` for text pages, whose selection and scrollbar belong to the window procedure),
/// `begin_pin_pan` unless `double_click` and then `press_carries_the_pin`.
///
/// GOTCHA: edge-before-popup holds inside this function only; `press_the_pin` (the window-proc
/// entry) tests `a_documents_press`, then `pinned_volume_press`, before calling this, so via the
/// window a document box or the volume panel wins over the edge. Direct callers (`pinned_press`
/// tests) see the edge-first order.
///
/// CONTRACT: `window: &dyn PinWindow` supplies the pointer, live box and capture so a test can
/// stand a recorder behind it; everything else the press means is the pin's.
pub(super) unsafe fn pinned_press_on(hwnd: HWND, x: i32, y: i32, window: &dyn PinWindow) -> bool {
    // ORDER: asked before any arm so one answer (`double_click`) serves the whole press; consumed by
    // `pinned_fps_press`, `pin_playlist::press` and the content arm (see `pin_double_click_press`).
    let double_click = pin_double_click_press(x, y);

    // ORDER (within this function): frame edge first, before panels floating over it — a panel is not
    // a frame, and the frame band is the only place a resize can begin; popups reach toward the right
    // and bottom edges, and a press in that band taken by a panel leaves those two sides unresizable.
    // GOTCHA: `press_the_pin` asks `pinned_volume_press` before calling this function, so via the
    // window procedure the volume panel can win over the edge; only direct callers see edge-first.
    //
    // A pair on an edge still begins a resize: `double_click` is not consulted here; only the content
    // arm's `!double_click` routes a pair to `press_carries_the_pin` instead of `begin_pin_pan`.
    let Some(caption) = pinned_caption_geometry() else {
        return false;
    };
    let framed = caption.frame != PinFrame::None;

    if framed {
        // GOTCHA: resolve the edge against the live client box (`pin_film_thumbnail::client_size`),
        // not `PinnedPreview::window_size` — after a maximize, display change or swap-held box the
        // remembered box can differ, making the middle of the real window an edge of the remembered
        // one and turning a carry press into a resize (same lesson as `begin_pin_drag`'s live
        // `window_box`). Fall back to `PinnedPreview::resize_edge` (remembered size) only when no
        // client box can be read (a test's fake window); see `pin_resize_edge`.
        let edge = pin_state().and_then(|pinned| {
            let pin = pinned.pin()?;
            let live = unsafe { pin_film_thumbnail::client_size(hwnd) };
            match live {
                Some(size) => pin_resize_edge(size, pin.dpi, x, y),
                None => pin.resize_edge(x, y),
            }
        });
        if let Some(edge) = edge {
            begin_pin_drag(hwnd, window, PinDragAction::Resize(edge), true);
            return true;
        }
    }

    // Popups float over the media and are answered before the caption/transport/card arms: the FPS
    // panel here (`pinned_fps_press`), then the volume panel (`pinned_volume_press`).
    // GOTCHA: `press_the_pin` also calls `pinned_volume_press` before this function, so on the
    // window path the volume panel (and a document box) beats the frame edge; this call is what
    // serves direct callers (`pinned_press` tests).
    if pinned_fps_press(hwnd, x, y, double_click) {
        return true;
    }
    if pinned_volume_press(hwnd, x, y) {
        return true;
    }

    // Close each popup on any press except its own button: the panel floats over the media and a
    // hand on the picture/title bar/edge is not on the level. The button is excluded because a
    // click on it is what toggles the popup — closing here would make the release reopen it at once
    // (`pinned_transport_release` volume/fps arms). See `pin_point_is_volume_button`,
    // `pin_point_is_fps_button`.
    if !pin_point_is_volume_button(x, y) && close_pin_volume() {
        render_layered_preview(hwnd);
    }
    if !pin_point_is_fps_button(x, y) && close_pin_fps() {
        render_layered_preview(hwnd);
    }

    // Menu while its panel is up: asked after the frame-edge/popup arms and before the caption,
    // transport and card arms — rows over the caption or bar must be answerable there, not swallowed
    // for a drag or a seek. Returns `true` for every press while the menu is up; a press outside the
    // panel closes it (see `pinned_menu_press`).
    // UNIT: screen coords (`client_to_screen`), because the panel is drawn in a window of its own
    // over the screen (see `pin_menu_window`).
    let (menu_x, menu_y) = client_to_screen(hwnd, x, y);
    if pinned_menu_press(hwnd, menu_x, menu_y) {
        return true;
    }

    // ORDER: the playlist band is asked before anything the card owns. The band is the pin's own
    // rows, not the card's: a press picks a row, a second press shows that file, and a press on a
    // band edge drags the band's height. Asked after the card arms, every one of those presses would
    // be a press on the card with no rows there (see `pin_playlist::press`).
    if pin_playlist::press(hwnd, x, y, double_click) {
        return true;
    }

    // A press the band did not take leaves the search field focused: `blur_the_search` drops the
    // caret, keeping the typed query applied because the list under the press is the one it asked
    // for (`pin_playlist::blur_the_search`). Does not consume the press.
    if pin_playlist::search_has_focus() {
        pin_playlist::blur_the_search();
        render_layered_preview(hwnd);
    }

    // NOTE: on a framed pin the edge arm above already answered any press in the frame band (a
    // resize), so reaching here means the press is inside the frame; `pinned_caption_geometry`
    // guarantees a caption height and `caption.wanted` gates the button hit test below.
    if y < caption.height {
        // CONTRACT: any press in the caption band (`y < caption.height`) drops text-page focus
        // (`text_caret::unfocus_page`) — walk, buttons and empty drag area alike; caret/selection
        // position is kept (see `text_caret::page_has_focus`). No other arm on the pin calls it.
        text_caret::unfocus_page();

        // GOTCHA: `caption.wanted` is false while the chrome is hidden — the top strip is then the
        // picture, so a press there falls through to `press_carries_the_pin`. A kind with no caption
        // (`caption.height == 0`, see `pinned_caption_height`) never enters this arm.
        if caption.wanted {
            let button = caption_button_at(x, y, &caption);
            if let Some(button) = button {
                if let Some(mut pinned) = pin_state() {
                    if let Some(pin) = pinned.pin_mut() {
                        pin.pressed = Some(button);
                    }
                }
                let _ = SetCapture(hwnd);
                render_layered_preview(hwnd);
                return true;
            }
        }

        press_carries_the_pin(hwnd, double_click, window);
        return true;
    }

    // Transport bar arm: the strip along the bottom of a kind that plays (see
    // `pinned_transport_press`).
    if pinned_transport_press(hwnd, x, y) {
        return true;
    }

    // Sound card controls (window buttons, row buttons and seek band; see
    // `pinned_audio_control_press`): drawn on the card rather than a strip, asked before the media
    // becomes a move handle — a hand on the rest of the card still carries the window.
    if pinned_audio_control_press(hwnd, x, y) {
        return true;
    }

    // GOTCHA: a model's band belongs to the scene, never the window — a press there turns the model
    // instead of carrying the pin; asked after the chrome arms because chrome rows belong to the pin
    // (see `f3d_player::press_the_models_band`).
    if f3d_player::press_the_models_band(hwnd, x, y) {
        return true;
    }

    if pinned_content_is_the_pins() {
        // A zoomed picture (box != client box) is carried by the hand, not the window: the press
        // moves the picture instead. GOTCHA: a pair is always routed to `press_carries_the_pin`
        // (`!double_click` skips `begin_pin_pan`) so the second press still centres/resets the window
        // instead of starting a pan.
        if !double_click && begin_pin_pan(hwnd, window) {
            return true;
        }

        press_carries_the_pin(hwnd, double_click, window);
        return true;
    }

    false
}

/// Test wrapper around `pinned_press_on` with `Win32PinWindow`: asks what a point of the pin means
/// without `press_the_pin`'s `a_documents_press`, `pinned_volume_press` or `pin_take_focus` gates.
#[cfg(test)]
pub(super) unsafe fn pinned_press(hwnd: HWND, x: i32, y: i32) -> bool {
    unsafe { pinned_press_on(hwnd, x, y, &Win32PinWindow) }
}

/// Left press on the pin's own window: dispatch through `a_documents_press`, `pinned_volume_press`
/// and `pinned_press_on`, then take the keyboard if `wants_the_keyboard` — in that order.
///
/// ORDER: the pointer/gesture work runs before `pin_take_focus`. A pin the user has not clicked is
/// not the foreground window, so the press must first begin its drag/resize (taking capture) and
/// only then do the synchronous window-manager work: `SetForegroundWindow`/`SetFocus` can deliver
/// messages back into this thread (see `pin_take_focus`); the z-order walk for the window behind
/// (`pin_lifecycle.rs::the_window_behind`) is deferred to
/// `pin_window.rs::hand_keyboard_back`. Asking for the keyboard first stood between press and
/// pointer — the "first click-and-hold does nothing, second works" bug.
///
/// CONTRACT: `wants_the_keyboard` is the caller's answer to "the pin is not the window the user is
/// in": `window_proc` passes `!pin_is_focused()`, tests stage it without a desktop.
///
/// CONTRACT: a press inside a document's box (`a_documents_press`) is answered `true` first — it is
/// the Chromium viewer's: nothing is carried or resized and the keyboard is not taken from it. Chrome
/// claims input only on its own strips, the band between them belongs to the viewer (see
/// `a_documents_press` and `PIN_DOCUMENT_MARGIN_PIXELS`).
pub(super) unsafe fn press_the_pin(
    hwnd: HWND,
    x: i32,
    y: i32,
    window: &dyn PinWindow,
    wants_the_keyboard: bool,
) -> bool {
    if a_documents_press(hwnd, x, y) {
        return true;
    }

    let answered =
        unsafe { pinned_volume_press(hwnd, x, y) || pinned_press_on(hwnd, x, y, window) };

    if wants_the_keyboard {
        unsafe { pin_take_focus(hwnd, window) };
    }

    answered
}

/// Whether a press on the pin's own window belongs to the document's viewer rather than the window:
/// `true` only while a viewer is up for this pin (`crate::engines::pdf_viewer::is_up_for`) and the
/// press (via `client_to_screen`) lands inside `the_documents_area` — the pin's content band less
/// `PIN_DOCUMENT_MARGIN_PIXELS` on every side.
///
/// The margin and caption row stay the pin's, so presses there still carry/resize; inside the
/// viewer's box the press is Chromium's (`true`, no focus/carry). No viewer up (or no content)
/// answers `false`: the band is then the pin's own raster, a handle like any other picture's.
unsafe fn a_documents_press(hwnd: HWND, x: i32, y: i32) -> bool {
    if !crate::engines::pdf_viewer::is_up_for(pinned_window().0 as isize) {
        return false;
    }

    let Some(content) = pinned_content() else {
        return false;
    };

    let area = super::pin_lifecycle::the_documents_area(content, dpi_at(content.0, content.1));
    let (screen_x, screen_y) = client_to_screen(hwnd, x, y);

    screen_x >= area.x
        && screen_x < area.x + area.width
        && screen_y >= area.y
        && screen_y < area.y + area.height
}

/// Left press on any control a pinned sound's card carries (see `audio_preview::control_at`): the
/// four window buttons in the top margin (`AlwaysOnTop`, `Detach`, `Minimize`, `Close`), the row
/// buttons (`Volume`, `Previous`, `Play`, `Next`) and the seek band — the card's own ways to seek
/// within the file and walk between files.
///
/// CONTRACT: hit-tested against the card's own layout with the pin's remembered options
/// (`pinned_audio_options`), not re-derived here. `Seek` is taken on the press: writes
/// `PIN_AUDIO_SEEK` for the loop (`settle_pinned_audio_seek`) and marks `AUDIO_CARD_DIRTY`, with no
/// capture and no drag; a zero/unknown duration refuses the seek and nothing else. Every other
/// control is held in `PinnedPreview::audio_pressed` with capture and clicked on release
/// (`pinned_audio_control_release`).
///
/// WHY deferred: card clock and sound player belong to the preview loop, so play/pause and seek are
/// left for it (see `settle_pinned_audio_toggle`).
pub(super) unsafe fn pinned_audio_control_press(hwnd: HWND, x: i32, y: i32) -> bool {
    // GOTCHA: can run while the media lock is held (the loop's audio block repaints the card under
    // it), so ask the pin's own facts, never `CURRENT_MEDIA`: `pin_shows_an_audio_card` (four pin
    // fields: `collapsed`, `transport_bar`, `overlay`, `frame == PinFrame::None`) and the
    // remembered `pinned_audio_options` for the same look — the press must match the layout the
    // card was drawn in, not the current configuration.
    let (shows, options) = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            Some((pin_shows_an_audio_card(pin), pinned_audio_options(pin)))
        })
        .unwrap_or((false, current_audio_options()));
    if !shows {
        return false;
    }

    // UNIT: a sound has no `PinFrame` and no caption/transport, so the card fills the window and its
    // media box width is `content.2 - content.0`; `media_point` maps the window point into the
    // media frame the card is painted in.
    let Some(content) = pinned_content() else {
        return false;
    };
    let Some((path, dpi)) = pinned_media_owner() else {
        return false;
    };
    let width = (content.2 - content.0).max(1) as u32;

    // CONTRACT: a file with unknown/zero length (`pinned_audio_duration` `None` or `<= 0.0`) is
    // drawn with a block across its track rather than a played part, so the seek arm refuses
    // (`false`) while every other card control still answers: `Previous`/`Next` are the caption
    // walk and `Volume` is this window's level, neither depending on file length.
    let duration = pinned_audio_duration(&path).filter(|length| *length > 0.0);

    let (media_x, media_y) = media_point(x, y);
    let Some(control) = audio_preview::control_at(media_x, media_y, width, dpi, options, true)
    else {
        return false;
    };

    match control {
        CardControl::Seek => {
            let Some(share) =
                audio_preview::bar_share_at(media_x, media_y, width, dpi, options, true)
            else {
                return false;
            };
            let Some(duration) = duration else {
                return false;
            };

            if let Ok(mut request) = PIN_AUDIO_SEEK.lock() {
                *request = Some((duration * share).clamp(0.0, duration));
            }
            AUDIO_CARD_DIRTY.store(true, Ordering::Release);
        }
        _ => {
            with_pin(|pin| pin.audio_pressed = Some(control));
            let _ = SetCapture(hwnd);
            render_layered_preview(hwnd);
        }
    }

    true
}

/// Release on a pinned sound's card controls: takes `PinnedPreview::audio_pressed`, releases
/// capture, and activates the control only if `pin_audio_control_at` still reports it under the
/// pointer (the caption-button click rule); `Seek` is a no-op here because it was taken on press.
/// CONTRACT: answers `true` whenever a press was armed, even if the pointer left the control
/// (repaint still owed). `Previous`/`Next` enqueue `PinCommand::PreviousFile`/`NextFile`, the same
/// caption walk; `Play` sets `PIN_AUDIO_TOGGLE` (`ask_pin_audio_toggle`); `Volume` toggles the
/// popup; `AlwaysOnTop`/`Minimize`/`Detach`/`Close` act on the pin as their caption counterparts.
pub(super) unsafe fn pinned_audio_control_release(hwnd: HWND, x: i32, y: i32) -> bool {
    // No card button was armed: decline without touching the pointer — the capture belongs to the
    // arm that took it, and `pinned_release`/`window_proc`'s `release_pin_capture` handle the rest.
    let Some(pressed) = pin_state().and_then(|mut pinned| pinned.pin_mut()?.audio_pressed.take())
    else {
        return false;
    };

    let _ = ReleaseCapture();

    let still_on_it = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            Some(pin_audio_control_at(pin, x, y) == Some(pressed))
        })
        .unwrap_or(false);

    if still_on_it {
        match pressed {
            // WHY deferred: the player's state (whether it is going) belongs to the loop; this sets
            // `PIN_AUDIO_TOGGLE`, drained by `settle_pinned_audio_toggle`.
            CardControl::Play => ask_pin_audio_toggle(),
            CardControl::Previous => ask_pin(PinCommand::PreviousFile),
            CardControl::Next => ask_pin(PinCommand::NextFile),
            // The panel floats over this app's own card, so raising the pin for it is harmless
            // rather than necessary (see `toggle_pin_volume`).
            CardControl::Volume => toggle_pin_volume(hwnd),
            CardControl::AlwaysOnTop => {
                super::pin_lifecycle::toggle_pin_always_on_top_from_the_pin();
            }
            // Minimize and Close act on the pin, not the sound: minimize collapses it
            // (`collapse_pin`), close ends pin, player and window together. Both are `PinCommand`s
            // queued for the loop, the same way the caption button arms ask them (see
            // `pin_command_request`).
            CardControl::Minimize => ask_pin(PinCommand::Minimize),
            // Detach: the pin becomes a standalone window of this process, same as the caption
            // button (see `pin_detach::detach_the_pinned_window`).
            CardControl::Detach => super::pin_detach::detach_the_pinned_window(),
            CardControl::Close => ask_pin(PinCommand::Close),
            CardControl::Seek => {}
        }
    }

    render_layered_preview(hwnd);
    true
}

/// Release on a pinned window, answering whether it was the pin's to act on: a pressed button
/// activates only if the pointer is still on it; otherwise the drag ends through `finish_pin_drag`
/// (a resize, or a text page whose display height changed, writes `PIN_BOX_REQUEST` for the tick's
/// `relayout_pinned_media`; both re-assert the band and repaint).
///
/// INVARIANT: an arm that declines must not touch the pointer; only the arm that owns the press may
/// release it. `ReleaseCapture` synchronously re-enters the window procedure with `WM_CAPTURECHANGED`
/// -> `pin_capture_lost`, so releasing from an arm with nothing armed would drop `pin.pressed`, the
/// bar's seek aim and the knob before the owning arm read them — every button on a pinned window
/// would become a no-op. A press no arm owns is given back once after every arm declines, by
/// `window_proc`'s last resort (`release_pin_capture`).
pub(super) unsafe fn pinned_release(hwnd: HWND, x: i32, y: i32, window: &dyn PinWindow) -> bool {
    // ORDER: the menu's armed hand-off first — it raises another program, so it must own the
    // release rather than the window it raises (see `pin_menu_hand_off_release`).
    if pin_menu_hand_off_release(hwnd) {
        return true;
    }
    // Then a press the playlist band took: a height drag, a thumb drag or a selection drag ends
    // and gives the pointer back; a row press has nothing left to do (see `pin_playlist::release`).
    if pin_playlist::release(hwnd) {
        return true;
    }

    // Volume knob drag: the press took capture and set `volume.dragging`; release settles the level
    // wherever the pointer is (`pinned_volume_release` -> `settle_pin_volume`).
    if pinned_volume_release(hwnd, window) {
        return true;
    }

    // FPS knob drag: the animated bar's own control, same gesture as the volume knob (see
    // `pinned_fps_press`).
    if pinned_fps_release(hwnd, window) {
        return true;
    }

    // Transport bar: whatever part a press took hold of (`transport.pressed`, `transport.seeking`,
    // `fps.seeking`) is the bar's until release (see `pinned_transport_release`).
    if pinned_transport_release(hwnd, x, y, window) {
        return true;
    }

    // Sound card controls next: same click-in-place rule; a press armed `pin.audio_pressed`
    // (`pinned_audio_control_release`).
    if pinned_audio_control_release(hwnd, x, y) {
        return true;
    }

    // Caption button gate: take `pin.pressed` (and the geometry it is hit-tested against) only;
    // the drag is left to `finish_pin_drag`, the shared end for a delivered release and for a
    // hook-carried drag ended by the tick (`settle_pinned_engine_drag`). A window press never arms
    // a caption button and a drag at once, so the two do not compete.
    // GOTCHA: a poisoned pin lock or state not `Up` returns `false` here without touching the
    // pointer; `window_proc`'s `release_pin_capture` last resort then gives back any capture.
    // `finish_pin_drag`'s no-drag path is what releases a capture with no drag record.
    let (pressed, caption_height, dpi, width, framed) = {
        let Some(mut pinned) = pin_state() else {
            return false;
        };
        let Some(pin) = pinned.pin_mut() else {
            return false;
        };

        let pressed = pin.pressed.take();
        let (width, _) = pin.window_size();
        (
            pressed,
            pin.caption,
            pin.dpi,
            width,
            pin.frame != PinFrame::None,
        )
    };

    if let Some(button) = pressed {
        let _ = ReleaseCapture();

        let still_on_it = y < caption_height
            && pin_chrome::button_at(
                x,
                y,
                width,
                caption_height,
                dpi,
                framed,
                full_mode_button_offered(),
            ) == Some(button);

        if still_on_it {
            match button {
                pin_chrome::CaptionButton::AlwaysOnTop => {
                    super::pin_lifecycle::toggle_pin_always_on_top_from_the_pin();
                }
                pin_chrome::CaptionButton::Minimize => ask_pin(PinCommand::Minimize),
                pin_chrome::CaptionButton::Maximize => ask_pin(PinCommand::Maximize),
                pin_chrome::CaptionButton::Close => ask_pin(PinCommand::Close),
                pin_chrome::CaptionButton::Previous => ask_pin(PinCommand::PreviousFile),
                pin_chrome::CaptionButton::Next => ask_pin(PinCommand::NextFile),
                // Detach: the standing pin becomes a standalone window of this process — tray pin
                // state cleared, tray spawns a replacement hover viewer; the window and file stay
                // put, nothing reopens. Called directly rather than queued as a `PinCommand` (no
                // loop round trip needed); no-op when already detached, no pin, or no free seam
                // viewer block (see `pin_detach::detach_the_pinned_window`).
                pin_chrome::CaptionButton::Detach => super::pin_detach::detach_the_pinned_window(),
                // Full Mode: the document's mode is turned over by repinning the file in the other
                // mode (`ask_for_a_repin`); the pin ends on the loop and comes back through a
                // synthetic hover, the setting left standing (see `pin_bubble::switch_document_mode`).
                pin_chrome::CaptionButton::FullMode => super::pin_bubble::switch_document_mode(),
                // Open With: the Shell gets the file here and now (opening a file is not the loop's
                // business), then `note_pin_handed_off` (the hook must not hover the program it
                // starts) and `request_pin_end` always — the pin's end is the loop's own, and a pin
                // left standing would be a topmost window over the program the press started.
                // Neither hand-off waits for the opened program to finish (see
                // `open_path_with_default_app`, `show_open_with_dialog`).
                // WHY unconditional: the old road read the Shell's answer and kept the pin on error
                // (a format with no association left a preview over the file), and detecting the
                // list button's end (child of the `rundll32` dialog, handler read either side)
                // depended on windows/threads this app does not own and could come back empty for a
                // cancelled dialog too. Trade-off: a cancelled list or a launch that started
                // nothing still takes the pin down (a hover to undo); the win is never leaving a
                // topmost preview over the started program.
                pin_chrome::CaptionButton::OpenWith => {
                    if let Some(path) = pinned_path() {
                        open_path_with_default_app(&path, hwnd);
                        note_pin_handed_off();
                        request_pin_end();
                    }
                }
                // Open With List: same order — `show_open_with_dialog` puts the Shell's list up,
                // then `note_pin_handed_off` + `request_pin_end` bring the pin down without waiting
                // for it. The list is carried onto the pin's box by a detached thread
                // (`carry_open_with_to`) so it stands where the pin stood and the press is not held
                // waiting for a window this app does not own; `open_with_snapshot` records dialogs
                // already up so only this press's window is moved.
                pin_chrome::CaptionButton::OpenWithList => {
                    if let Some(path) = pinned_path() {
                        let before = open_with_snapshot();
                        show_open_with_dialog(&path);
                        if let Some(box_) = window_origin(hwnd) {
                            let at = (box_.0, box_.1, box_.0 + box_.2, box_.1 + box_.3);
                            std::thread::spawn(move || carry_open_with_to(at, before));
                        }
                        note_pin_handed_off();
                        request_pin_end();
                    }
                }
            }
        }

        render_layered_preview(hwnd);
        return true;
    }

    // Only a resize re-applies the pointer's last place before the drag ends: the release can arrive
    // before the move that carried it, and the window is owed the box the hand let go on.
    // `apply_pin_drag` reads the cursor itself and returns early when `drag.carried == point`, so an
    // already-settled drag costs nothing.
    if carried_drag().is_some_and(|drag| matches!(drag.action, PinDragAction::Resize(_))) {
        apply_pin_drag(hwnd);
    }

    finish_pin_drag(hwnd, window)
}
