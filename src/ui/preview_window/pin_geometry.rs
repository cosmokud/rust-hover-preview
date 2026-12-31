//! Pinned window box geometry: frame policy per media kind, maximize/restore/reset-size boxes,
//! edge/corner resize limits, display-change re-box, carry to the adjacent display, and the
//! per-tick `PinCommand` pump.

use super::*;

use super::displays::{display_at, the_display_beside};
use super::pin_trace::note_pin_trace;
use crate::formats::routing::NavCategory;

/// Drag slop for a collapsed pin bubble
/// (`src/ui/preview_window/pin_bubble.rs::drag_pin_bubble`): Manhattan pointer travel above
/// `logical_px(96, PIN_DRAG_SLOP_PIXELS).max(2)` = 4 px sets `PIN_BUBBLE_MOVED` (and
/// `PIN_BUBBLE_CARRIED`); below it `drag_pin_bubble` returns without moving the bubble, so a
/// shivering click stays a click (`bubble_click_restores` still needs a focused bubble). UNIT:
/// logical px at fixed 96 DPI (not display-scaled).
pub(super) const PIN_DRAG_SLOP_PIXELS: f32 = 4.0;
/// Pixels of a pinned window kept inside its display's work area by `clamp_pinned_box`
/// (`src/ui/preview_window/layout.rs::clamp_pinned_box_by`). UNIT: logical px at 100%, DPI-scaled
/// and `.max(8)` physical px, capped at the box's own width/height. `clamp_pinned_box` allows the
/// top edge above the work-area top (this much of the bottom stays on screen);
/// `clamp_pinned_box_within_top` pins the top instead.
pub(super) const PIN_KEEP_ON_SCREEN_PIXELS: f32 = 64.0;
/// Resize edge-band depth along a pinned window's edge: 8 logical px at 100% (Windows' 4 px frame
/// + 4 px pad). UNIT: logical px; `src/ui/preview_window/pin_lifecycle.rs::pin_resize_edge` uses
///
/// `logical_px(dpi, PIN_RESIZE_BORDER_PIXELS).max(2)` physical px.
pub(super) const PIN_RESIZE_BORDER_PIXELS: f32 = 8.0;
/// Extra depth added to the edge band at a corner: corner zone = `border +
/// logical_px(dpi, PIN_RESIZE_CORNER_EXTRA_PIXELS).max(1)` physical px from each edge
/// (`src/ui/preview_window/pin_lifecycle.rs::pin_resize_edge`), widening the smallest target and
/// the top-right corner that shares rows with the caption buttons.
pub(super) const PIN_RESIZE_CORNER_EXTRA_PIXELS: f32 = 4.0;
/// Minimum media-box extent per axis enforced by `resize_pinned_content`: UNIT logical px at 100%
/// -> `logical_px(dpi, PIN_MIN_MEDIA_PIXELS).max(8)` physical px whichever edge/corner is dragged
/// (window box adds chrome around it; see `pinned_window_box_of`).
pub(super) const PIN_MIN_MEDIA_PIXELS: f32 = 48.0;
/// Margin of the pin's own pixels around a Full-Mode document's Chromium viewer on every side
/// (`src/ui/preview_window/pin_lifecycle.rs::the_documents_area`:
/// `logical_px(dpi, PIN_DOCUMENT_MARGIN_PIXELS).max(1)`).
///
/// Same 8 logical px as `PIN_RESIZE_BORDER_PIXELS`, so the left/right/bottom margin lies inside
/// the resize edge band (`src/ui/preview_window/pin_lifecycle.rs::pin_resize_edge`) and a press
/// there resizes instead of falling through to the desktop; the caption above the content is the
/// drag area. The band is painted opaque in `palette.background` (caption colour), not
/// transparent (`src/ui/preview_window/paint.rs::render_pinned_preview_at`).
pub(super) const PIN_DOCUMENT_MARGIN_PIXELS: f32 = 8.0;
/// Repaint interval (ms) for a pin showing a transport bar: the tick repaints while
/// `pin.transport_bar && !pin.collapsed` and
/// `last_pin_repaint.elapsed() >= PIN_TRANSPORT_REPAINT_MS`
/// (`src/ui/preview_window/event_loop.rs`). Same 250 ms as
/// `src/ui/preview_window/audio_engine.rs::AUDIO_CARD_REPAINT` for the sound card's clock.
pub(super) const PIN_TRANSPORT_REPAINT_MS: u64 = 250;

/// How a pinned window's edges and caption behave; decided by the media kind (and document mode)
/// in `pin_frame`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinFrame {
    /// Fixed media aspect: any edge/corner scales both axes, keeping the media's shape.
    Shaped,
    /// Laid out into any box: an edge resizes that edge alone.
    Free,
    /// Sound card: own size, no resize and no maximize.
    None,
}

pub(super) fn pin_frame(kind: Option<MediaType>, document_is_full: bool) -> PinFrame {
    match kind {
        // None: sound card is its own size (moved by caption/band, never resized/maximized).
        // Shaped: both video kinds carry the file's own pixel shape — `Video` is drawn through a
        // film host the Shell stretches into the band, `NativeVideo` is Media Foundation frames
        // scaled into it — so a box of another shape would stretch the picture. Box changes only
        // refit/resize the host or engine; no player restart
        // (`src/ui/preview_window/pin_install.rs::relayout_pinned_media`).
        Some(MediaType::Audio) => PinFrame::None,
        Some(MediaType::Video) | Some(MediaType::NativeVideo) => PinFrame::Shaped,
        // Pdf is the only kind whose frame depends on `document_is_full`:
        // Full Mode: Free — Chromium's viewer fits pages to any box, so edges move one at a time;
        //   `pin_overlay_chrome` then returns false, giving the pin chrome strips (caption above
        //   the viewer, not painted over it).
        // Preview Mode: Shaped — the band is the single raster page this app paints (as in a
        //   hover), so the box keeps the page's aspect; chrome overlays the page.
        Some(MediaType::Pdf) => {
            if document_is_full {
                PinFrame::Free
            } else {
                PinFrame::Shaped
            }
        }
        Some(MediaType::Text) | Some(MediaType::Archive | MediaType::Peazip) => PinFrame::Free,
        _ => PinFrame::Shaped,
    }
}

/// Media kind currently on screen (`CURRENT_MEDIA`, blocking `lock`; `None` if none loaded or lock
/// poisoned). Not for window-procedure/hook roads that may run while the preview loop holds
/// `CURRENT_MEDIA` — use `current_media_type_try` there.
pub(super) fn current_media_type() -> Option<MediaType> {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type))
}

/// Non-blocking `current_media_type` (`CURRENT_MEDIA.try_lock()`): `None` while the lock is held
/// (preview loop mutating media) or poisoned. Used by window-procedure/menu roads:
/// `src/ui/preview_window/pin_menu.rs::pin_band_is_the_models`,
/// `src/ui/preview_window/pin_menu.rs::pin_right_click_answer`,
/// `src/ui/preview_window/pin_chrome_layout.rs::pin_ask_keyboard_back`,
/// `src/ui/preview_window/event_loop.rs` middle-press model band,
/// `src/ui/preview_window/f3d_player.rs::{the_models_window, press_the_models_band_with,
/// the_press_over_a_model_is_the_engines}`.
pub(super) fn current_media_type_try() -> Option<MediaType> {
    CURRENT_MEDIA
        .try_lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type))
}

/// Re-box the pinned window on the display it is on now after a display/DPI change
/// (`WM_DISPLAYCHANGE`/`WM_DPICHANGED` set `DISPLAY_RESET`; `src/ui/preview_window/event_loop.rs`
/// calls this on the tick): resolve DPI/screen height/work area at `content` top-left, build the
/// new box (`pin_replaced_box`), clamp with `clamp_pinned_box`, then write
/// `dpi`/`screen_height`/`caption`/`content`, `reset_pin_zoom`, and return
/// `PreviewMessage::PinBox` so the loop relayouts media.
///
/// CONTRACT: `pin.restore` and `pin.bound` are left untouched; nothing is replayed from the
/// pointer or torn down (a pin's media cannot be re-read from the cursor, unlike a hover — see
/// `reset_preview_after_display_change`). Returns `None` if the pin walked/changed restore since
/// the read.
pub(super) fn replace_pinned_window() -> Option<PreviewMessage> {
    // ORDER: snapshot the pin with `pin_box_inputs` and drop the pin lock before measuring
    // (`HoverFacts::read`/`media_dimensions` do file I/O); this thread pumps the pin window's
    // messages, so a held lock stalls it (see `src/ui/preview_window/pin_swap.rs::PinSwapSpace`).
    let PinBoxInputs {
        path,
        hover_facts,
        frame,
        overlay,
        transport_bar,
        content,
        restore,
        ..
    } = pin_box_inputs()?;
    // Resolve the display at `content` top-left (`MonitorFromPoint` nearest): dpi, screen height
    // and work area all come from where the pin is now, not from the display it left.
    let dpi = dpi_at(content.0, content.1);
    let screen_height = screen_height_at(content.0, content.1);
    let bounds = work_area_at(content.0, content.1);
    // Caption height is stored and DPI-scaled (`pinned_caption_height`), so recompute it for the
    // new DPI; transport height is recomputed from `pin.dpi` on demand (`pinned_transport_height`).
    let caption = pinned_caption_height(dpi, current_media_type());
    let room = pinned_room(bounds, dpi, transport_bar, overlay, caption);
    // Shape is measured only for a maximized pin (`restore.is_some()`): its box is the file
    // refitted to the new room; an unmaximized pin keeps its pixel box (`pin_replaced_box`).
    let shape = restore
        .is_some()
        .then(|| {
            let dims = match hover_facts
                .as_deref()
                .filter(|facts| facts.probe.path() == path.as_path())
            {
                Some(facts) => media_dimensions_of(facts, &path, bounds, dpi, screen_height),
                None => media_dimensions(&path, bounds, dpi, screen_height),
            };
            dims.filter(|shape| !box_is_the_wait(*shape))
        })
        .flatten();
    let content = clamp_pinned_box(
        pin_replaced_box(PinMaximize {
            frame,
            content,
            restore,
            shape,
            room,
        }),
        dpi,
        &DESKTOPS,
    );
    let mut pinned = pin_state()?;
    let pin = pinned.pin_mut()?;
    // Compare-and-write under one lock: skip if `pin.path != path || pin.restore != restore`
    // (walk/maximize/restore/drag landed since the read); the road that changed the pin lays out
    // its own box (same guard as `toggle_pin_maximized`).
    if pin.path != path || pin.restore != restore {
        return None;
    }
    pin.dpi = dpi;
    pin.screen_height = screen_height;
    pin.caption = caption;
    pin.content = content;
    reset_pin_zoom(pin);
    Some(PreviewMessage::PinBox(content))
}

/// New content box for a pin put back on a display (`replace_pinned_window`).
///
/// CONTRACT: unmaximized (`restore.is_none()`): keeps `content`'s top-left and pixel size, fitted
/// down proportionally only when the new room is smaller (`pinned_media_box(.., Percent(100))`; no
/// DPI-ratio scaling). Maximized: re-runs maximize on the new room via `pin_maximize_decided`
/// (`restore: None`), while the caller keeps the old `pin.restore` (still maximized on the display
/// it landed on). Unmaximized keeps `content`'s top-left; maximized box is centred in `room`.
/// Caller clamps position with `clamp_pinned_box`.
pub(super) fn pin_replaced_box(asked: PinMaximize) -> ScreenRegion {
    let PinMaximize {
        frame,
        content,
        restore,
        shape,
        room,
    } = asked;
    if restore.is_none() {
        let size = (
            (content.2 - content.0).max(1) as u32,
            (content.3 - content.1).max(1) as u32,
        );
        let (width, height) = pinned_media_box(size, room, PreviewScale::Percent(100));
        return (content.0, content.1, content.0 + width, content.1 + height);
    }
    pin_maximize_decided(PinMaximize {
        frame,
        content,
        restore: None,
        shape,
        room,
    })
    .0
}

/// Toggle the pin between maximized (Fit to Screen) and its remembered restore box.
///
/// Maximize: fit the file's shape to the room (`pinned_room` = work area minus caption/transport
/// bands, or the work area for overlay chrome), scaled up as well as down
/// (`pinned_media_box(.., FitToScreen)`) and centred in that room (`pin_maximize_decided`). Free
/// frames take the whole room. Restore: `pin_maximize_decided` returns `previous` unchanged when
/// no shape is known, else `pin_restored_box(shape, previous, room)` (previous size as ceiling,
/// fitted to the current file's shape, centred in the current room).
///
/// A hand move/resize ends the maximize as it happens: `pin_restore_box` drops `restore` on any
/// box change, so the caption shows maximize again and this maximizes the hand's box instead.
/// Writes `pin.restore`, `pin.content`, `pin.bound` (longest side), `reset_pin_zoom`; requests
/// `PreviewMessage::PinBox`.
pub(super) fn toggle_pin_maximized(request: &mut Option<PreviewMessage>) {
    // ORDER: `pin_box_inputs` snapshots the pin and drops the lock before measuring
    // (`media_dimensions_of` reads the file); this thread pumps the pin window's messages
    // (see `src/ui/preview_window/pin_swap.rs::PinSwapSpace`).
    let Some(PinBoxInputs {
        path,
        hover_facts,
        dpi,
        screen_height,
        frame,
        overlay,
        transport_bar,
        caption,
        content,
        restore,
        ..
    }) = pin_box_inputs()
    else {
        return;
    };

    let bounds = work_area_at(content.0, content.1);
    let room = pinned_room(bounds, dpi, transport_bar, overlay, caption);
    let shape = match hover_facts
        .as_deref()
        .filter(|facts| facts.probe.path() == path.as_path())
    {
        Some(facts) => media_dimensions_of(facts, &path, bounds, dpi, screen_height),
        None => media_dimensions(&path, bounds, dpi, screen_height),
    }
    .filter(|shape| !box_is_the_wait(*shape));

    // Snapshot of the incoming `pin.restore` for the compare-and-write below: a changed
    // `pin.path` or `pin.restore` means a walk/other toggle/drag landed since the read.
    let maximize = restore;
    let (content, restore) = pin_maximize_decided(PinMaximize {
        frame,
        content,
        restore,
        shape,
        room,
    });

    let content = clamp_pinned_box(content, dpi, &DESKTOPS);

    // INVARIANT: compare and write under one `pin_state` lock — skip if `pin.path != path ||
    // pin.restore != maximize`; a walk or toggle since the read leaves the write to its own tick.
    let written = pin_state()
        .and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            if pin.path != path || pin.restore != maximize {
                return None;
            }

            pin.restore = restore;
            pin.content = content;
            // `bound` = longest side of the box just chosen: maximize/restore set the ceiling
            // later swapped-in files are fitted into, like a pulled edge (`PinnedPreview::bound`).
            pin.bound = Some((content.2 - content.0).max(content.3 - content.1).max(1));
            reset_pin_zoom(pin);
            Some(())
        })
        .is_some();

    if written {
        *request = Some(PreviewMessage::PinBox(content));
    }
}

/// Double-click reset (`PinCommand::ResetSize`, asked only when `pin_double_click_center` and
/// `pin_double_click_reset_size` are on —
/// `src/ui/preview_window/pin_input.rs::press_carries_the_pin`): re-size the pin to what a fresh
/// take-up would give at current settings and centre it on its display.
///
/// Size: measure the file as its kind is measured (`media_dimensions_of`, ignoring wait boxes),
/// fit to `room` (`pinned_room` minus playlist rows) at `effective_preview_scale_of(hover,
/// current_hover_scales())` (`pinned_media_box`). `PinFrame::None` (sound card) skips the measure
/// and keeps current content size — the card was taken up at its own scale
/// (`PinnedPreview::audio_scale`), and measuring it at a changed setting would draw a card at one
/// size in a box fitted for another. A `None` shape/measure result also keeps current size and
/// only moves; `pin.restore = None` drops any maximize.
///
/// Box road: unlike `centre_pinned_window` (move only), this writes `pin.restore = None`,
/// `pin.bound = Some(longest side)`, `pin.content`, `reset_pin_zoom` and returns
/// `PreviewMessage::PinBox`. `src/ui/preview_window/event_loop.rs` answers with
/// `relayout_pinned_media(.., BoxChange)` + `relayout_text_for_the_box` + `show_pinned_window` +
/// `place_pinned_siblings` (video host refits, no player restart; picture decodes only when its
/// held frame does not cover the box; engine page/viewer/card re-placed).
pub(super) fn reset_pinned_size(request: &mut Option<PreviewMessage>) {
    // ORDER: snapshot the pin with `pin_box_inputs` and drop the lock before measuring (see
    // `toggle_pin_maximized`).
    let Some(PinBoxInputs {
        path,
        hover_facts,
        dpi,
        screen_height,
        frame,
        overlay,
        transport_bar,
        caption,
        content,
        restore,
        playlist,
    }) = pin_box_inputs()
    else {
        return;
    };

    // Display picked from the middle of the window box (`pinned_window_box_of`, no playlist band),
    // not a media corner; `centre_pinned_window` uses `PinnedPreview::window_box()` (includes
    // playlist).
    let window = pinned_window_box_of(content, dpi, transport_bar, overlay, caption);
    let bounds = work_area_at((window.0 + window.2) / 2, (window.1 + window.3) / 2);
    // Playlist band rows belong to the window: subtract them from `room.bottom` so the card is
    // centred above the band and the full window (card + band) lands centred in the work area —
    // same whole-window rule as `centre_pinned_window`.
    let room = pinned_room(bounds, dpi, transport_bar, overlay, caption);
    let room = ScreenBounds {
        bottom: (room.bottom - playlist).max(room.top + 1),
        ..room
    };

    let hover = hover_facts
        .filter(|facts| facts.probe.path() == path.as_path())
        .unwrap_or_else(|| Arc::new(HoverFacts::read(&path)));
    let shape = match frame {
        PinFrame::None => None,
        _ => media_dimensions_of(&hover, &path, bounds, dpi, screen_height)
            .filter(|shape| !box_is_the_wait(*shape)),
    };
    let size = match shape {
        Some(shape) => pinned_media_box(
            shape,
            room,
            effective_preview_scale_of(&hover, current_hover_scales()),
        ),
        // No shape (wait box filtered above, unreadable file, or keyless card): keep current
        // content size and only centre it. (Maximize instead fits to room —
        // `pin_maximize_decided`.)
        None => (
            (content.2 - content.0).max(1),
            (content.3 - content.1).max(1),
        ),
    };

    // Reset any wheel zoom to filling the new box: the reset size is the file's/settings', not
    // the hand's (`src/ui/preview_window/pin_zoom.rs::reset_pin_zoom`).
    let content = clamp_pinned_box(centred_box(size, room), dpi, &DESKTOPS);

    // INVARIANT: compare and write under one `pin_state` lock — skip if `pin.path != path ||
    // pin.restore != restore`; the road that changed the pin re-boxes on its own tick.
    let written = pin_state()
        .and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            if pin.path != path || pin.restore != restore {
                return None;
            }

            pin.restore = None;
            // `bound` = longest side of the reset box: ceiling later swapped-in files are fitted
            // into (`PinnedPreview::bound`).
            pin.bound = Some((content.2 - content.0).max(content.3 - content.1).max(1));
            pin.content = content;
            reset_pin_zoom(pin);
            Some(())
        })
        .is_some();

    if written {
        *request = Some(PreviewMessage::PinBox(content));
    }
}

/// Inputs to `pin_maximize_decided`: frame policy (`frame`), current media box (`content`),
/// restore box if maximized (`restore`), measured file shape (`shape`, file pixel dimensions;
/// `None` = unknown or wait box), and layout room (`room`, physical px).
pub(super) struct PinMaximize {
    pub(super) frame: PinFrame,
    pub(super) content: ScreenRegion,
    pub(super) restore: Option<ScreenRegion>,
    pub(super) shape: Option<(u32, u32)>,
    pub(super) room: ScreenBounds,
}

/// Pure maximize/restore transition: returns `(new content box, new restore box)`.
///
/// CONTRACT: incoming `restore == Some(previous)` -> restore branch, returns `(previous unchanged
/// if shape is None, else pin_restored_box(shape, previous, room), None)`. Incoming `restore ==
/// None` -> maximize branch, returns `(centred_box(fitted size, room), Some(content))`; `Free`
/// frame fits the room exactly, others fit `shape` (or `content` size if no shape) at
/// `FitToScreen`.
///
/// Callers that apply the box as a window-level choice set `pin.bound = Some(longest side)`
/// themselves (`toggle_pin_maximized`, `reset_pinned_size`,
/// `carry_pinned_window_to_the_display_beside_with` maximized branch); `replace_pinned_window`
/// leaves `bound` untouched.
pub(super) fn pin_maximize_decided(asked: PinMaximize) -> (ScreenRegion, Option<ScreenRegion>) {
    let PinMaximize {
        frame,
        content,
        restore,
        shape,
        room,
    } = asked;

    match restore {
        // Restore branch: `previous` is the pre-maximize box, kept only because no hand has
        // moved the window since (`pin_restore_box`).
        // `shape == Some`: fit the current file's shape into `previous`'s size and centre it in
        // `room` (`pin_restored_box`) — a pin that walked to a different-shape file is not
        // stretched into the old box.
        // `shape == None` (measure pending / no shape): return `previous` unchanged.
        Some(previous) => (
            shape.map_or(previous, |shape| pin_restored_box(shape, previous, room)),
            None,
        ),
        None => {
            let (width, height) = match frame {
                // `Free` frame: no shape to fit, maximize = the whole room.
                PinFrame::Free => (
                    (room.right - room.left).max(1),
                    (room.bottom - room.top).max(1),
                ),
                // `Shaped`/`None` frame: fit the file's own measured shape to the room
                // (`FitToScreen`, up or down), not the current box (a fit of some other file).
                _ => {
                    let shape = shape.unwrap_or_else(|| {
                        // No shape known (measure pending / shapeless file): use the current
                        // content box dimensions as the shape and fit them to the room.
                        (
                            (content.2 - content.0).max(1) as u32,
                            (content.3 - content.1).max(1) as u32,
                        )
                    });
                    pinned_media_box(shape, room, PreviewScale::FitToScreen)
                }
            };

            (centred_box((width, height), room), Some(content))
        }
    }
}

/// Snapshot of the pin state box decisions need, read by `pin_box_inputs` under one `pin_state`
/// lock so the lock is released before any measurement/file read (`media_dimensions_of`,
/// `HoverFacts::read`); same rule as `src/ui/preview_window/pin_swap.rs::PinSwapSpace`.
///
/// Readers: `replace_pinned_window`, `toggle_pin_maximized`, `reset_pinned_size`,
/// `carry_pinned_window_to_the_display_beside_with`.
pub(super) struct PinBoxInputs {
    pub(super) path: PathBuf,
    /// Cached `HoverFacts` for the pin; callers reuse it only when `facts.probe.path() == path`.
    pub(super) hover_facts: Option<Arc<HoverFacts>>,
    pub(super) dpi: u32,
    pub(super) screen_height: u32,
    pub(super) frame: PinFrame,
    pub(super) overlay: bool,
    pub(super) transport_bar: bool,
    /// Caption height above the media (px, DPI-scaled; `pinned_caption_height`); subtracted from
    /// the display work area by `pinned_room`.
    pub(super) caption: i32,
    /// Media box on screen (`PinnedPreview::content`).
    pub(super) content: ScreenRegion,
    /// Pre-maximize box while maximized (`None` = not maximized).
    pub(super) restore: Option<ScreenRegion>,
    /// Playlist band rows under the card (`pin_playlist::playlist_rows`); `reset_pinned_size`
    /// subtracts them from the room bottom so the full window (card + band) is centred.
    pub(super) playlist: i32,
}

pub(super) fn pin_box_inputs() -> Option<PinBoxInputs> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;

    Some(PinBoxInputs {
        path: pin.path.clone(),
        hover_facts: pin.hover_facts.clone(),
        dpi: pin.dpi,
        screen_height: pin.screen_height,
        frame: pin.frame,
        overlay: pin.overlay,
        transport_bar: pin.transport_bar,
        caption: pin.caption,
        content: pin.content,
        restore: pin.restore,
        playlist: pin_playlist::playlist_rows(pin),
    })
}

/// Restore box for a file of `shape`: `previous` (the pre-maximize box, any shape) used as a
/// bounding box, fitted to `shape` at `FitToScreen` (`pinned_media_box`) and centred in `room`.
///
/// CONTRACT: result aspect = `shape`; result width/height <= `previous` width/height per axis
/// (never grown past the user's chosen size; `shape` scales up or down inside it); a
/// different-shape file walked to while maximized is not stretched into `previous`. Position =
/// centred in current `room` (`centred_box`), not `previous` origin.
pub(super) fn pin_restored_box(
    shape: (u32, u32),
    previous: ScreenRegion,
    room: ScreenBounds,
) -> ScreenRegion {
    let chosen = ScreenBounds {
        left: 0,
        top: 0,
        right: (previous.2 - previous.0).max(1),
        bottom: (previous.3 - previous.1).max(1),
    };

    centred_box(
        pinned_media_box(shape, chosen, PreviewScale::FitToScreen),
        room,
    )
}

/// CONTRACT: keep `restore` unchanged while `dragged_from == dragged_to` (no effective box
/// change: press did not move, or box already held at the room edge); drop it (`None`) on any
/// changed box — moved or resized — ending the maximize so the caption shows maximize again and
/// the button maximizes (`toggle_pin_maximized`).
///
/// Callers: `apply_pin_drag` (Move/Resize), `centre_pinned_window`,
/// `carry_pinned_window_to_the_display_beside_with`.
pub(super) fn pin_restore_box(
    restore: Option<ScreenRegion>,
    dragged_from: ScreenRegion,
    dragged_to: ScreenRegion,
) -> Option<ScreenRegion> {
    let restore = restore?;

    if dragged_from == dragged_to {
        return Some(restore);
    }

    None
}

/// `size` (min 1 per axis) centred in `room`; an oversized size pins to `room`'s top-left
/// (`(room_extent - size).max(0) / 2`). Point-centred counterpart for swaps: `centred_at`.
pub(super) fn centred_box(size: (i32, i32), room: ScreenBounds) -> ScreenRegion {
    let (width, height) = (size.0.max(1), size.1.max(1));
    let left = room.left + ((room.right - room.left) - width).max(0) / 2;
    let top = room.top + ((room.bottom - room.top) - height).max(0) / 2;

    (left, top, left + width, top + height)
}

/// `size` (min 1 per axis) centred on a point. Swaps centre on the pin's current media-box middle
/// (`src/ui/preview_window/pin_swap.rs::pin_swap_centre`), or the room middle before that
/// (`src/ui/preview_window/pin_swap.rs::pin_update_box`, `src/ui/preview_window/pin_install.rs`
/// cold-pin keep-box). No clamping here: callers keep the box on display afterwards
/// (`src/ui/preview_window/pin_swap.rs::pin_swap_content` -> `clamp_pinned_box_within_top`).
pub(super) fn centred_at(size: (i32, i32), centre: (i32, i32)) -> ScreenRegion {
    let (width, height) = (size.0.max(1), size.1.max(1));
    let left = centre.0 - width / 2;
    let top = centre.1 - height / 2;

    (left, top, left + width, top + height)
}

/// Content (media) box for a double-click centre: `window` (full window box incl. bands) centred
/// in `room` with size unchanged, then converted back to media via `content_box_of` (subtracts
/// caption/transport/playlist bands unless overlay;
/// `src/ui/preview_window/pin_input.rs::content_box_of`).
///
/// The unit centred is the full window: overlay-chrome kinds have `window == media` and a
/// screen-fitted window is already centred, so centring opens no gap; banded kinds centre the
/// window incl. bands so `centre_pinned_window` + `SetWindowPos` lands the whole window in the
/// middle (`pin_overlay_chrome`).
pub(super) fn centred_pin_box(
    window: ScreenRegion,
    dpi: u32,
    transport: bool,
    overlay: bool,
    caption: i32,
    playlist: i32,
    room: ScreenBounds,
) -> ScreenRegion {
    let size = ((window.2 - window.0).max(1), (window.3 - window.1).max(1));

    content_box_of(
        centred_box(size, room),
        dpi,
        transport,
        overlay,
        caption,
        playlist,
    )
}

/// Drain queued `PinCommand`s — caption/menu/taskbar buttons, pinned-window keys, hook-table
/// keys — answer at most one non-caret command this tick, and end the pin with
/// `Reason::MediaGone` when `pin_media_is_alive(navigating)` is false.
///
/// CONTRACT (walk): `Previous`/`Next` call `step_pinned_file` when the focused text caret does
/// not take them; `PreviousFile`/`NextFile` always do; arrow/page/`Home`/`End` call
/// `step_pinned_file`/`jump_pinned_file` when the caret or playlist band does not take them.
/// Those ask the planner thread (`src/ui/preview_window/pin_walk.rs::ask_pin_walk`/
/// `ask_pin_walk_jump`), set `*wait` (`PinWait`, spinner arc) and return `None`; the `PinStep`
/// answer arrives later as `PreviewMessage::PinAnswered` and
/// `src/ui/preview_window/event_loop.rs` installs it into `pin_walk`. No current arm returns
/// `Some(PinStep)` here (caller still does `pin_walk = Some(walk)` on `Some`). Unshowable files
/// are stepped over on refusal, bounded by the walk's order list
/// (`src/ui/preview_window/pin_walk.rs::PinStep::step_over`,
/// `src/ui/preview_window/pin_walk.rs::pin_step_off`).
///
/// WHY keys answered here, not in the window procedure: meaning depends on the media kind and
/// the player belongs to the loop. `TogglePlayback`, and `PinKey` when a Space shortcut is in
/// charge, call `toggle_pinned_by_key` (`src/ui/preview_window/pin_playback.rs`): video transport
/// pause/resume, or the sound card's clock (`toggle_pinned_audio`; an FFmpeg sound hold kills its
/// player and resume restarts a new one at the held second via `restart_pinned_audio`; the card
/// is repainted at once via `AUDIO_CARD_DIRTY` instead of waiting for the 250 ms
/// `AUDIO_CARD_REPAINT` cadence).
#[allow(clippy::too_many_arguments)] // Pump state + hwnd; arity is deliberate.
pub(super) unsafe fn pin_command_request(
    hwnd: HWND,
    request: &mut Option<PreviewMessage>,
    wait: &mut Option<PinWait>,
    audio_started: &mut Option<Instant>,
    audio_start_offset: &mut f64,
    audio_paused: &mut Option<f64>,
    navigating: bool,
    anchor: Option<NavCategory>,
) -> Option<PinStep> {
    // Drain every queued command: caret moves the focused text page takes (`command_move` notes
    // each and returns `Some`) are all consumed in one pass and settled later this tick by
    // `text_caret::settle`; the first other command is answered and the loop breaks, re-queueing
    // the rest in order (`return_pin_commands`) — at most one non-caret command per tick.
    let mut step = None;
    let mut commands = take_pin_commands();
    while let Some(command) = commands.first().copied() {
        commands.remove(0);

        let the_caret_took_it = matches!(
            command,
            PinCommand::Previous
                | PinCommand::Next
                | PinCommand::CaretUp
                | PinCommand::CaretDown
                | PinCommand::PageBack
                | PinCommand::PageOn
                | PinCommand::PageTop
                | PinCommand::PageBottom
        ) && text_caret::command_move(command).is_some();

        if the_caret_took_it {
            continue;
        }

        step = match command {
            PinCommand::Close => {
                *request = Some(end_pin_state(Reason::Closed));
                None
            }
            PinCommand::Minimize => {
                collapse_pin();
                None
            }
            PinCommand::MinimizeTo(target) => {
                collapse_pin_to(target);
                None
            }
            PinCommand::MinimizeToAt(target, point) => {
                collapse_pin_to_at(target, Some(point));
                None
            }
            PinCommand::Restore => {
                restore_pin(&Win32PinWindow, PinRestore::Pressed);
                None
            }
            PinCommand::CameBack => {
                restore_pin(&Win32PinWindow, PinRestore::TheShell);
                None
            }
            PinCommand::Maximize => {
                toggle_pin_maximized(request);
                None
            }
            PinCommand::ResetSize => {
                reset_pinned_size(request);
                None
            }
            // Carry to the adjacent display: a maximized pin refits to the target room and
            // translates `restore`; an unmaximized pin keeps pixel size and is refused if the
            // target has no room (`carry_pinned_window_to_the_display_beside`).
            PinCommand::MoveToDisplay(side) => {
                carry_pinned_window_to_the_display_beside(hwnd, side, request);
                None
            }
            PinCommand::Previous => {
                // `Previous`: the focused text page's caret already took it at the top of the loop
                // (`command_move` -> `continue`); otherwise walk the folder back
                // (`step_pinned_file(-1)`; async planner ask, sets `wait`).
                match text_caret::command_move(PinCommand::Previous) {
                    Some(()) => None,
                    None => step_pinned_file(-1, wait, anchor),
                }
            }
            PinCommand::Next => match text_caret::command_move(PinCommand::Next) {
                Some(()) => None,
                None => step_pinned_file(1, wait, anchor),
            },
            // `PreviousFile`/`NextFile`: folder walk only (caption chevrons/menu/bubble/taskbar),
            // never the page caret — distinct from `Previous`/`Next` (`PinCommand::PreviousFile`).
            PinCommand::PreviousFile => step_pinned_file(-1, wait, anchor),
            PinCommand::NextFile => step_pinned_file(1, wait, anchor),
            // `CaretUp`/`CaretDown`: focused text page's caret (consumed at top of loop, noted for
            // `text_caret::settle`), else the playlist band's picked row
            // (`pin_playlist::step_the_pick` returns true when band is up), else the folder walk
            // (`step_pinned_file(±1)`).
            command @ (PinCommand::CaretUp | PinCommand::CaretDown) => {
                let direction = if matches!(command, PinCommand::CaretUp) {
                    -1
                } else {
                    1
                };
                match text_caret::command_move(command) {
                    Some(()) => None,
                    // Band is up and took the arrow: move its picked row instead of walking files
                    // (`pin_playlist::step_the_pick`).
                    None if pin_playlist::step_the_pick(direction) => None,
                    None => step_pinned_file(direction, wait, anchor),
                }
            }
            // `PageBack`/`PageOn`: a screenful of the focused text caret (consumed at top of loop),
            // else folder walk ±1 (`step_pinned_file`).
            command @ (PinCommand::PageBack | PinCommand::PageOn) => {
                match text_caret::command_move(command) {
                    Some(()) => None,
                    None => step_pinned_file(
                        if matches!(command, PinCommand::PageBack) {
                            -1
                        } else {
                            1
                        },
                        wait,
                        anchor,
                    ),
                }
            }
            // `PageTop`/`PageBottom`: page line end (Ctrl: document end) is taken by the caret at
            // the top of the loop (`text_caret::command_move`). Fallback: `page_has_focus()`
            // without a held page steps the walk -1/+1; else playlist band jumps to its
            // first/last row
            // (`pin_playlist::jump_the_pick`); else `jump_pinned_file` — a jump, NOT a step: a `-1`
            // step from the first file would wrap to the last
            // (`src/ui/preview_window/pin_walk.rs::PinStep::jump`).
            command @ (PinCommand::PageTop | PinCommand::PageBottom) => {
                let to_the_end = matches!(command, PinCommand::PageBottom);
                if text_caret::page_has_focus() {
                    step_pinned_file(if to_the_end { 1 } else { -1 }, wait, anchor)
                } else if pin_playlist::jump_the_pick(to_the_end) {
                    None
                } else {
                    jump_pinned_file(to_the_end, wait, anchor)
                }
            }
            // `FindNext` (F3 / page row): with find bar open steps its query (`text_find`); else
            // finds next occurrence of the page's non-empty selection; no-op without one
            // (`src/ui/preview_window/text_selection.rs::find_next_in_text_preview`).
            PinCommand::FindNext => {
                find_next_in_text_preview(hwnd);
                None
            }
            // `PinKey`: collapsed -> restore (`PinRestore::Pressed`); else close
            // (`Reason::Closed`), unless a Space shortcut is in charge (video/audio,
            // `a_space_shortcut_is_in_charge_of`) and `Prioritize Shortcuts` is off, then toggle
            // playback (`toggle_pinned_by_key`).
            PinCommand::PinKey => {
                if pin_is_collapsed() {
                    restore_pin(&Win32PinWindow, PinRestore::Pressed);
                } else if pin_shortcuts_prioritize()
                    || !a_space_shortcut_is_in_charge_of(current_media_type())
                {
                    *request = Some(end_pin_state(Reason::Closed));
                } else {
                    toggle_pinned_by_key(audio_started, audio_start_offset, audio_paused);
                }
                None
            }
            PinCommand::TogglePlayback => {
                toggle_pinned_by_key(audio_started, audio_start_offset, audio_paused);
                None
            }
            PinCommand::NextSubtitle => {
                step_pinned_subtitle();
                None
            }
            // `PlayRow` (`Return`): `pin_playlist::play_the_pick` plays the sound card band's
            // picked row when one is picked; with no pick (band down, nothing picked) a
            // plain-`Return` open key opens the pinned file instead
            // (`pin_open_includes_plain_enter`, `open_the_pinned_file`), and when the open key was
            // rebound away from plain `Return` it is a no-op.
            PinCommand::PlayRow => {
                if !pin_playlist::play_the_pick() && pin_open_includes_plain_enter() {
                    open_the_pinned_file(hwnd);
                }
                None
            }
            // `OpenWithDefaultApp`: open key pressed in the pin's own window, any spelling except
            // plain `Return` (`src/ui/preview_window/window_proc.rs` key arm excludes it; plain
            // `Return` arrives as `PlayRow` on both window-proc and hook roads and falls through
            // when no row is picked).
            PinCommand::OpenWithDefaultApp => {
                open_the_pinned_file(hwnd);
                None
            }
        };

        break;
    }

    if !commands.is_empty() {
        return_pin_commands(commands);
    }

    // INVARIANT: `pin_media_is_alive(navigating)` false ends the pin with `Reason::MediaGone`:
    // CURRENT_MEDIA is None, the film player is gone, native video stopped, or the engine page is
    // not behind its path. `navigating`, bubble-pause and collapsed pins are exempt (see
    // `src/ui/preview_window/pin_lifecycle.rs::pin_media_is_alive`).
    if !pin_media_is_alive(navigating) {
        *request = Some(end_pin_state(Reason::MediaGone));
    }

    step
}

/// Release pointer capture iff `hwnd` currently holds it; no-op for any other window.
///
/// WHY: press arms on a pin take capture with `SetCapture` (`pin_drag.rs::begin_pin_drag` through
/// `PinWindow::capture`; transport, volume, FPS, caption, audio-card, text, playlist and menu
/// press arms directly). Each owning arm releases on its release (`pinned_release`,
/// `release_the_pointer`); this is the cleanup for roads that discard press state without a
/// release, and the `WM_LBUTTONUP` last resort (`window_proc.rs`).
///
/// GOTCHA: a pin rebuilt over another (`pin_install.rs::take_up_pinned_window_with_facts` builds
/// `dragging: None`) loses the drag record without a release. A window still holding capture then
/// receives every mouse message on the desktop, answers no clicks, and keeps the last edge cursor
/// until another window captures the pointer. `event_loop.rs` calls this before a take-up and on
/// menu dismiss; `WM_PIN_RELEASE_POINTER` (watchdog), `pin_menu.rs`, `pin_bubble.rs` and
/// `PinWindow::release_capture` (`pin_lifecycle.rs::Win32PinWindow`, used by
/// `pin_drag.rs::release_the_pointer`) also call it.
pub(super) unsafe fn release_pin_capture(hwnd: HWND) {
    if GetCapture() == hwnd {
        let _ = ReleaseCapture();
    }
}

/// Apply the live pointer to the drag in hand: Move/Resize drag from the press-start box
/// (`drag.window`, `drag.from`), Pan adjusts `PinZoom` and never the window box.
///
/// CONTRACT: reads the cursor live (`cursor_screen_point`), so a skipped pass costs nothing.
/// `drag.carried == point` early-returns; `begin_pin_drag` seeds `carried` with `(i32::MIN, i32::MIN)`.
///
/// GOTCHA: the Resize branch blocks for one display frame in `DwmFlush()` (paces composed-band
/// paints; see inline); Move and Pan do not block.
pub(super) unsafe fn apply_pin_drag(hwnd: HWND) {
    let (drag, dpi, transport, overlay, frame, caption, playlist) = {
        let Some(pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin() else {
            return;
        };
        let Some(drag) = pin.dragging else {
            return;
        };

        (
            drag,
            pin.dpi,
            pin.transport_bar,
            pin.overlay,
            pin.frame,
            pin.caption,
            // Playlist rows are window rows, not media: pass them to `content_box_of` or a move
            // turns the band into card content and then adds another band below it (see
            // `pin_input.rs::content_box_of` and `pin_playlist::playlist_rows`).
            pin_playlist::playlist_rows(pin),
        )
    };

    let Some(point) = cursor_screen_point() else {
        return;
    };
    // Idempotence: pointer messages, the tick (`settle_pinned_engine_drag`) and the final resize
    // apply in `pinned_release` can ask again with the pointer unmoved; `drag.carried` remembers
    // the last applied point so an unchanged ask costs nothing (sentinel seed in `begin_pin_drag`).
    if drag.carried == point {
        return;
    }
    let (dx, dy) = (point.0 - drag.from.0, point.1 - drag.from.1);

    // Pan: picture moves while the window stays put. Handled before the box is computed: `from`
    // is `PinZoom::pan` at press start (`pin_input.rs::begin_pin_pan`), so the new pan is
    // `from + (pointer - drag.from)`, scaled by `home_share` below. A `SetWindowPos` per pointer
    // move here would move the window the hand never asked to move (see `pin_zoom.rs::PinZoom`).
    if let PinDragAction::Pan { from } = drag.action {
        let carried = (from.0 + dx as f32, from.1 + dy as f32);
        let moved = pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            let zoom = pin.zoom?;
            // `home_share` releases the pan offset only over the last notch of overhang, matching
            // the wheel's own scaling (`src/ui/preview_window/pin_zoom.rs::pin_zoom_to`): a hand
            // cannot leave an offset near the fit that the wheel would then have to drop in one
            // frame.
            let window = region_size(pin.content).0 as f32;
            let share = home_share(zoom.drawn.0 - window, window);
            let carried = (carried.0 * share, carried.1 * share);

            // A hand on the picture ends any wheel travel: snap `toward` to the current drawn width
            // (the loop's `pin_zoom_oversize_box` then relayouts at this settled size) and clear
            // `bounce` (same takeover rule as a notch ending a bounce, see `pin_zoom_bounce`).
            let mut settled = zoom;
            settled.pan = carried;
            settled.toward = zoom.drawn.0;
            settled.bounce = 0.0;
            pin.zoom = Some(settled);
            // Record the last applied point for the early-return comparison above.
            if let Some(drag) = pin.dragging.as_mut() {
                drag.carried = point;
            }
            Some(())
        });

        // Defer painting to the preview loop's tick: set the pan-repaint latch instead of
        // composing a band per pointer report (`a_pan_owes_a_repaint`, `A_PAN_OWES_A_REPAINT`).
        if moved.is_some() {
            a_pan_owes_a_repaint();
        }
        return;
    }

    let asked = match drag.action {
        // Unreachable: Pan returned above; a pan never asks for a window box.
        PinDragAction::Pan { .. } => return,
        PinDragAction::Move => (
            drag.window.0 + dx,
            drag.window.1 + dy,
            drag.window.2 + dx,
            drag.window.3 + dy,
        ),
        PinDragAction::Resize(edge) => resize_pinned_window(
            drag.window,
            edge,
            dx,
            dy,
            dpi,
            transport,
            overlay,
            frame,
            caption,
            playlist,
        ),
    };
    let window = clamp_pinned_box(asked, dpi, &DESKTOPS);
    let content = content_box_of(window, dpi, transport, overlay, caption, playlist);

    let was = {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        // Any Move/Resize that changed the box drops the maximize (`pin_restore_box` returns
        // `Some` only when `dragged_from == dragged_to`): caption reverts to maximize and the
        // button maximizes again instead of restoring.
        pin.restore = pin_restore_box(pin.restore, pin.content, content);
        let was = pin.content;
        pin.content = content;
        // Move carries the zoom's ideal centre by the clamped delta `(content - was)` so the next
        // wheel notch grows about where the hand left the box (`PinZoom::carried`); Resize resets
        // zoom to a fill of the new content box below.
        if matches!(drag.action, PinDragAction::Move) {
            if let Some(zoom) = pin.zoom.as_mut() {
                zoom.carried((content.0 - was.0, content.1 - was.1));
            }
        }
        // Resize writes the swap bound: longest side of the new content box, at least 1
        // (`PinnedPreview::bound`); Move leaves the bound untouched.
        if matches!(drag.action, PinDragAction::Resize(_)) {
            pin.bound = Some((content.2 - content.0).max(content.3 - content.1).max(1));
            // Resize returns the picture to filling the new box (`reset_pin_zoom` reads the
            // just-written `pin.content`): a fill left at the old box would look like a pan of the
            // picture to the next press instead of a window handle (`pin_input.rs::begin_pin_pan`).
            reset_pin_zoom(pin);
        }
        // Record the last applied point for the early-return comparison above.
        if let Some(drag) = pin.dragging.as_mut() {
            drag.carried = point;
        }
        was
    };

    let (width, height) = (window.2 - window.0, window.3 - window.1);

    // Move: no repaint. A layered window's surface moves with the window, so a move is one
    // `SetWindowPos` (+ `place_pinned_siblings` below) per pointer move, not a repainted
    // display-sized band.
    //
    // Resize: the box changes size, so the band must be recomposed (`compose_media_into_band`) —
    // `render_pinned_preview_at` passes frame, destination point and size to `UpdateLayeredWindow`
    // in one call. `SetWindowPos` first then repaint would leave the old surface at the old origin
    // inside a window already at the new one, once per pointer move: contents jump on every
    // edge/corner except bottom-right, whose origin does not move (see
    // `paint.rs::render_layered_preview_at` GOTCHA).
    if matches!(drag.action, PinDragAction::Resize(_)) {
        // Text page: the only kind laid out for the dragged box instead of scaled into it
        // (`src/ui/preview_window/pointer.rs::relayout_text_for_the_box` redraws at content size);
        // every other kind
        // keeps its decoded frame, scaled into the band by the paint below.
        relayout_text_for_the_box(content);

        // ORDER (film host): the host is a top-level `WS_POPUP` window (not a `WS_CHILD` of the
        // pin) that owns the pin's chrome, so nothing clips it to the pin. Growth: repaint the pin
        // at the new larger box first, then place siblings — the host's old band stays inside the
        // new box. Shrink: place siblings (host) first, then repaint the pin — the new host band is
        // already inside the old box. The reverse order would show film outside the pin frame for
        // one pointer move (see `a_resize_step_grows`).
        //
        // GOTCHA: on a growth the newly exposed strip is briefly the pin's own alpha-1 hit-test
        // claim (desktop shows through) until the host catches up. Milder than film outside the
        // frame, and not paintable over: chrome sits above the film, so an opaque band would hide
        // the picture for the whole step. (While the host was a `WS_CHILD`, clipped by its parent,
        // the opposite order was free.)
        let grew = a_resize_step_grows(was, content);
        pin_resize_probe::begin_step(window, grew);
        if grew {
            render_pinned_preview_at(hwnd, window.0, window.1);
            place_pinned_siblings();
        } else {
            place_pinned_siblings();
            render_pinned_preview_at(hwnd, window.0, window.1);
        }
        pin_resize_probe::end_step();

        // Pacing: a resize step paints a full composed band (`resample_into_band`; ~2.3 ms
        // measured for 1920x1080) while a pointer can report ~1000 positions/s — several per
        // display frame — on the thread the preview tick shares. Without pacing the tick starves
        // (playing animation stutters, as it did during a pan before `A_PAN_OWES_A_REPAINT`).
        // `DwmFlush` blocks one display frame, letting queued pointer moves coalesce; the next
        // pass reads the live pointer. A compositor that refuses the flush falls back to pointer
        // pace. The step's paint increments `PIN_PAINTS`, so the following tick's
        // `the_pin_owes_a_paint` skips the duplicate paint
        // (`src/ui/preview_window/tick.rs::the_pin_owes_a_paint`).
        //
        // SAFETY: `DwmFlush` takes no arguments, touches no app state, and only asks the
        // compositor to flush a frame (returns `HRESULT`).
        let _ = DwmFlush();

        // Band z-order is not re-asked per step: `band_place()` reads the setting and held-band
        // flags, not the box, so re-placing per pointer move costs a DWM reorder for nothing.
        // `pin_drag.rs::begin_pin_drag` and `finish_pin_drag` ask it once at each end
        // (`pin_film_host::place_the_pin_in_the_band`).
    } else {
        // Move without z-order change (`SWP_NOZORDER | SWP_NOACTIVATE`): the band order
        // (engine page above the pin) is established at take-up and by
        // `src/engines/webview_preview/host.rs::Host::place` (`put_window` raises the page above
        // the pin); re-asserting TOPMOST per move fights it with a DWM reorder each. The
        // insert-after argument is `HWND::default()` because `SWP_NOZORDER` ignores it — naming a
        // band here reads as a raise but is not one.
        let _ = SetWindowPos(
            hwnd,
            HWND::default(),
            window.0,
            window.1,
            width,
            height,
            SWP_NOACTIVATE | SWP_NOZORDER,
        );

        // Siblings in the media band (film/model host, engine page, PDF viewer, page thumbnail)
        // follow the moved pin window; on a resize the grow/shrink order above applies (see
        // `pin_lifecycle.rs::place_pinned_siblings`).
        place_pinned_siblings();

        // Trace-only: when the pin trace is on, read the rect back via `window_origin` and log a
        // mismatch against the requested `(left, top, width, height)` — detects another road
        // overriding the drag's box.
        if pin_trace::wanted() {
            if let Some(stands) = window_origin(hwnd) {
                if stands != (window.0, window.1, width, height) {
                    note_pin_trace!(
                        "the pin's box did not take: asked {}x{}+{}+{} stands {}x{}+{}+{}",
                        width,
                        height,
                        window.0,
                        window.1,
                        stands.2,
                        stands.3,
                        stands.0,
                        stands.1
                    );
                }
            }
        }
    }
}

/// Set by `apply_pin_drag` when a pan moved the picture; cleared by the next pinned paint
/// (`the_pan_was_drawn`) and read by the preview tick (`the_pan_owes_a_repaint`).
///
/// WHY deferred: a pan's paint composes the whole band through the sampler (`resample_into_band`;
/// ~2.3 ms measured for a 1920x1080 band off a 3840x2160 frame), and a pointer can report ~1000
/// positions/s — several per display frame — on the thread running the preview tick. Painting per
/// pointer report starves the tick (animation stops while the hand moves) and paces the pan at
/// sampler speed. The move instead writes `PinZoom::pan` and this latch; the loop paints on its
/// tick, paced by `wait_for_the_compositor` (one paint per display frame, shared with a playing
/// picture's paint).
static A_PAN_OWES_A_REPAINT: AtomicBool = AtomicBool::new(false);

/// Record that a pan moved the picture since the last pinned paint (Release store).
pub(super) fn a_pan_owes_a_repaint() {
    A_PAN_OWES_A_REPAINT.store(true, Ordering::Release);
}

/// Whether a pan moved the picture since the last pinned paint (Acquire load); the preview tick
/// ORs this into `needs_repaint` and paces the wait with `wait_for_the_compositor`.
pub(super) fn the_pan_owes_a_repaint() -> bool {
    A_PAN_OWES_A_REPAINT.load(Ordering::Acquire)
}

/// Clear the pan-repaint latch; called at the top of `paint.rs::render_pinned_preview_at` on every
/// pinned paint (also when no pin is found, so the latch cannot stick and repaint every tick).
/// Every pinned paint — tick, wheel travel, resize, pan — composes `PinZoom`'s current pan (see
/// `render_pinned_preview_at`).
pub(super) fn the_pan_was_drawn() {
    A_PAN_OWES_A_REPAINT.store(false, Ordering::Release);
}

/// Whether a resize step grew the content/window on either axis; chooses the commit order of the
/// pin paint and sibling placement in `apply_pin_drag`.
///
/// Per axis rather than by area: boxes nest per axis, and a box pulled wider and shorter crosses
/// its old box (no order keeps the film host inside it). Equal extents return `false` (shrink
/// order); both commits then write the same boxes, so the choice is unobservable.
pub(super) fn a_resize_step_grows(was: ScreenRegion, now: ScreenRegion) -> bool {
    (now.2 - now.0) > (was.2 - was.0) || (now.3 - now.1) > (was.3 - was.1)
}

/// Centre a pinned window on the display it mostly stands on, size untouched: double-click on the
/// window body when `pin_double_click_center()` is on and `pin_double_click_reset_size()` is off
/// (`pin_input.rs::press_carries_the_pin`).
///
/// CONTRACT: move-only road — no `PreviewMessage::PinBox`, no relayout, no player restart; updates
/// `pin.content`, then `SetWindowPos` + `place_pinned_siblings`. `reset_pin_zoom` resets any wheel
/// zoom to fill the same-size box (see `apply_pin_drag`).
///
/// Display picked from the middle of `PinnedPreview::window_box()`, not a corner, so a window
/// straddling two displays belongs to the one it mostly covers.
///
/// Maximize: `pin_restore_box(restore, old_content, new_content)` drops `restore` unless the box
/// is unchanged (same rule as a drag move).
pub(super) unsafe fn centre_pinned_window(hwnd: HWND) {
    let Some((window, was, restore, dpi, transport, overlay, caption, playlist)) = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            Some((
                pin.window_box(),
                pin.content,
                pin.restore,
                pin.dpi,
                pin.transport_bar,
                pin.overlay,
                pin.caption,
                // Playlist rows are part of `pin.window_box()`: `centred_pin_box` subtracts them
                // (via `content_box_of`) from the centred window rect to recover the card's media
                // box; the full window (card + band) is what ends up centred.
                pin_playlist::playlist_rows(pin),
            ))
        })
    else {
        return;
    };

    let room = work_area_at((window.0 + window.2) / 2, (window.1 + window.3) / 2);
    let content = centred_pin_box(window, dpi, transport, overlay, caption, playlist, room);

    {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        pin.restore = pin_restore_box(restore, was, content);
        pin.content = content;
        reset_pin_zoom(pin);
    }

    let placed = pinned_window_box_of(content, dpi, transport, overlay, caption);
    // Re-add the playlist band: `pinned_window_box_of` returns content + caption/transport only,
    // while the full window box includes `pin_playlist::playlist_rows` (see
    // `PinnedPreview::window_box`).
    let placed = (placed.0, placed.1, placed.2, placed.3 + playlist);
    let size = ((placed.2 - placed.0).max(1), (placed.3 - placed.1).max(1));
    // `SWP_NOZORDER` ignores the insert-after argument: `HWND::default()` makes this a move, not a
    // raise.
    let _ = SetWindowPos(
        hwnd,
        HWND::default(),
        placed.0,
        placed.1,
        size.0,
        size.1,
        SWP_NOACTIVATE | SWP_NOZORDER,
    );
    place_pinned_siblings();
}

/// Destination box for a window carried to the display beside its own, or `None` when no display
/// is on that side (`displays.rs::the_display_beside`; no wrap-around) or the target work area is
/// smaller than the box.
///
/// CONTRACT: move, never resize — the returned box has the same pixel size as `window`. A window
/// wider/taller than the target is refused, not scaled, and
/// `carry_pinned_window_to_the_display_beside_with` returns without changing state.
///
/// Placement: preserves the window centre's offset from the source work-area centre, applied to
/// the target work-area centre; an offset landing past the target edges is slid along them
/// (clamped into the target work area). UNIT: physical px; `window` is the full window box
/// including the playlist band.
pub(super) fn carried_pin_box(
    displays: &dyn Displays,
    window: ScreenRegion,
    side: PinSide,
) -> Option<ScreenRegion> {
    let from = display_at(
        displays,
        (window.0 + window.2) / 2,
        (window.1 + window.3) / 2,
    )
    .work_area;
    let to = the_display_beside(displays, from, side)?;

    let size = ((window.2 - window.0).max(1), (window.3 - window.1).max(1));
    if size.0 > to.right - to.left || size.1 > to.bottom - to.top {
        return None;
    }

    let offset = (
        (window.0 + window.2) / 2 - (from.left + from.right) / 2,
        (window.1 + window.3) / 2 - (from.top + from.bottom) / 2,
    );
    let left = ((to.left + to.right) / 2 + offset.0 - size.0 / 2).clamp(to.left, to.right - size.0);
    let top = ((to.top + to.bottom) / 2 + offset.1 - size.1 / 2).clamp(to.top, to.bottom - size.1);

    Some((left, top, left + size.0, top + size.1))
}

/// Translate an unmaximized restore rect from one display work area to another (`from`/`to`,
/// `from_dpi`/`to_dpi`).
///
/// UNIT: physical px. Width, height and centre offset are scaled by `to_dpi / from_dpi` (`i64`
/// intermediate, truncating) only when both DPIs are nonzero and differ; dimensions are clamped
/// to the target work-area size, the offset applied to the target centre, and the rect clamped
/// inside the target work area. Callers: `carry_pinned_window_to_the_display_beside_with`, tests.
pub(super) fn translate_restore_rect(
    previous: ScreenRegion,
    from: ScreenBounds,
    to: ScreenBounds,
    from_dpi: u32,
    to_dpi: u32,
) -> ScreenRegion {
    let prev_w = if from_dpi > 0 && to_dpi > 0 && from_dpi != to_dpi {
        ((previous.2 - previous.0).max(1) as i64 * to_dpi as i64 / from_dpi as i64) as i32
    } else {
        (previous.2 - previous.0).max(1)
    }
    .min((to.right - to.left).max(1));

    let prev_h = if from_dpi > 0 && to_dpi > 0 && from_dpi != to_dpi {
        ((previous.3 - previous.1).max(1) as i64 * to_dpi as i64 / from_dpi as i64) as i32
    } else {
        (previous.3 - previous.1).max(1)
    }
    .min((to.bottom - to.top).max(1));

    let offset_x = if from_dpi > 0 && to_dpi > 0 && from_dpi != to_dpi {
        (((previous.0 + previous.2) / 2 - (from.left + from.right) / 2) as i64 * to_dpi as i64
            / from_dpi as i64) as i32
    } else {
        (previous.0 + previous.2) / 2 - (from.left + from.right) / 2
    };

    let offset_y = if from_dpi > 0 && to_dpi > 0 && from_dpi != to_dpi {
        (((previous.1 + previous.3) / 2 - (from.top + from.bottom) / 2) as i64 * to_dpi as i64
            / from_dpi as i64) as i32
    } else {
        (previous.1 + previous.3) / 2 - (from.top + from.bottom) / 2
    };

    let to_cx = (to.left + to.right) / 2;
    let to_cy = (to.top + to.bottom) / 2;
    let max_left = (to.right - prev_w).max(to.left);
    let max_top = (to.bottom - prev_h).max(to.top);
    let left = (to_cx + offset_x - prev_w / 2).clamp(to.left, max_left);
    let top = (to_cy + offset_y - prev_h / 2).clamp(to.top, max_top);

    (left, top, left + prev_w, top + prev_h)
}

/// Carry a pinned window to the display beside the one it stands on: `Win`+`Shift`+Left/Right
/// while the pin is the window the user is in (`src/shell/key_input.rs::pin_win_chord` ->
/// `window_proc.rs::hook_pin_win_chord` -> `PinCommand::MoveToDisplay`); real `DESKTOPS`.
///
/// Maximized (`restore` is `Some`): refit to the target display — `pin_maximize_decided` with
/// `restore: None` and shape read via `media_dimensions` at target DPI/screen height — translate
/// `restore` with `translate_restore_rect`, update `dpi`/`screen_height`/`caption`/`bound`,
/// reset zoom, request `PreviewMessage::PinBox`.
/// Unmaximized: move-only via `carried_pin_box` at the same pixel size (slid along target edges),
/// refused when the target has no room; restore stays `None` via `pin_restore_box`, then
/// `SetWindowPos`, `place_pinned_siblings`.
pub(super) unsafe fn carry_pinned_window_to_the_display_beside(
    hwnd: HWND,
    side: PinSide,
    request: &mut Option<PreviewMessage>,
) {
    carry_pinned_window_to_the_display_beside_with(hwnd, side, &DESKTOPS, request);
}

/// `carry_pinned_window_to_the_display_beside` against an injected `Displays` (test seam); the
/// maximized branch writes only if `pin.path` and `pin.restore` still match the snapshot.
pub(super) unsafe fn carry_pinned_window_to_the_display_beside_with(
    hwnd: HWND,
    side: PinSide,
    displays: &dyn Displays,
    request: &mut Option<PreviewMessage>,
) {
    let Some(PinBoxInputs {
        path,
        dpi,
        frame,
        overlay,
        transport_bar,
        caption,
        content,
        restore,
        playlist,
        ..
    }) = pin_box_inputs()
    else {
        return;
    };

    if let Some(previous) = restore {
        let from = display_at(
            displays,
            (content.0 + content.2) / 2,
            (content.1 + content.3) / 2,
        )
        .work_area;
        let Some(to) = the_display_beside(displays, from, side) else {
            note_pin_trace!("carry: no display beside {side:?}");
            return;
        };

        let target_display =
            display_at(displays, (to.left + to.right) / 2, (to.top + to.bottom) / 2);
        let target_dpi = target_display.dpi;
        let target_screen_height = target_display.screen_height;
        let target_caption = pinned_caption_height(target_dpi, current_media_type());
        let room = pinned_room(to, target_dpi, transport_bar, overlay, target_caption);
        let shape = media_dimensions(&path, to, target_dpi, target_screen_height)
            .filter(|shape| !box_is_the_wait(*shape));

        let (maximized_content, _) = pin_maximize_decided(PinMaximize {
            frame,
            content,
            restore: None,
            shape,
            room,
        });
        let maximized_content = clamp_pinned_box(maximized_content, target_dpi, displays);
        let new_restore = translate_restore_rect(previous, from, to, dpi, target_dpi);

        let written = pin_state()
            .and_then(|mut pinned| {
                let pin = pinned.pin_mut()?;
                if pin.path != path || pin.restore != restore {
                    return None;
                }

                pin.dpi = target_dpi;
                pin.screen_height = target_screen_height;
                pin.caption = target_caption;
                pin.content = maximized_content;
                pin.restore = Some(new_restore);
                pin.bound = Some(
                    (maximized_content.2 - maximized_content.0)
                        .max(maximized_content.3 - maximized_content.1)
                        .max(1),
                );
                reset_pin_zoom(pin);
                Some(())
            })
            .is_some();

        if written {
            *request = Some(PreviewMessage::PinBox(maximized_content));
        }
        return;
    }

    let placed = pinned_window_box_of(content, dpi, transport_bar, overlay, caption);
    let window = (placed.0, placed.1, placed.2, placed.3 + playlist);

    let Some(moved) = carried_pin_box(displays, window, side) else {
        note_pin_trace!("carry: no room for the pin on the display {side:?}");
        return;
    };

    let content = content_box_of(moved, dpi, transport_bar, overlay, caption, playlist);
    {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        pin.restore = pin_restore_box(restore, window, moved);
        pin.content = content;
        reset_pin_zoom(pin);
    }

    let placed = pinned_window_box_of(content, dpi, transport_bar, overlay, caption);
    let placed = (placed.0, placed.1, placed.2, placed.3 + playlist);
    let size = ((placed.2 - placed.0).max(1), (placed.3 - placed.1).max(1));
    let _ = SetWindowPos(
        hwnd,
        HWND::default(),
        placed.0,
        placed.1,
        size.0,
        size.1,
        SWP_NOACTIVATE | SWP_NOZORDER,
    );
    // Re-place siblings in the media band after the move (film/model host, engine page, PDF
    // viewer, page thumbnail); same tail as `centre_pinned_window` (see `place_pinned_siblings`).
    place_pinned_siblings();
}

/// Window box after dragging `window` by `edge` by `(dx, dy)`: `content_box_of` -> `pinned_room`
/// of the work area at the content centre -> `resize_pinned_content` -> `pinned_window_box_of`.
#[allow(clippy::too_many_arguments)] // Each argument is a distinct fact about the pin and its drag.
pub(super) fn resize_pinned_window(
    window: ScreenRegion,
    edge: PinResize,
    dx: i32,
    dy: i32,
    dpi: u32,
    transport: bool,
    overlay: bool,
    frame: PinFrame,
    caption: i32,
    playlist: i32,
) -> ScreenRegion {
    let content = content_box_of(window, dpi, transport, overlay, caption, playlist);
    let bounds = work_area_at(
        content.0 + (content.2 - content.0) / 2,
        content.1 + (content.3 - content.1) / 2,
    );

    resize_pinned_content(
        PinSpace {
            content,
            room: pinned_room(bounds, dpi, transport, overlay, caption),
            overlay,
            transport,
            caption,
        },
        edge,
        dx,
        dy,
        dpi,
        frame,
    )
}

/// Media box + room that `resize_pinned_content` is arithmetic on; bundled so the resize
/// geometry needs no display lookup and tests can pin a room directly.
pub(super) struct PinSpace {
    pub(super) content: ScreenRegion,
    pub(super) room: ScreenBounds,
    /// Forwarded (with `transport`/`caption`) to `pinned_window_box_of` to convert the returned
    /// media box to the window box: unchanged for overlay chrome, else media + caption top +
    /// transport bottom.
    pub(super) overlay: bool,
    /// Whether the transport strip is shown; forwarded to `pinned_window_box_of`.
    pub(super) transport: bool,
    /// Caption height in px; forwarded to `pinned_window_box_of`.
    pub(super) caption: i32,
}

/// Resize geometry against an explicit `room` (no display lookup): apply edge `edge` by
/// `(dx, dy)` to `space.content` and return the resulting window box.
///
/// CONTRACT: `frame == PinFrame::Free` resizes each axis independently. Any other frame keeps
/// `space.content`'s aspect ratio: the dragged axis drives, the other is derived from aspect,
/// both are clamped, and the driven axis is re-derived from the clamped other (final ceiling
/// clamp can override aspect only when the room is smaller than the floor-aspect fit). Placement
/// pins the edge opposite the dragged one; an axis the hand is not on stays centred on its old
/// line clamped into `room` (exception below for a box already off-room). For a corner, the two
/// aspect-fit candidates (`wanted.0` width-driven, `wanted.1` height-driven) are compared by
/// squared error before room clamps, then both sides are scaled by one
/// `share = min(ceiling.0 / width, ceiling.1 / height, 1)` — the box moves with the hand and
/// stops at the room edge without jumping.
///
/// UNIT/limits: px. Floor = `logical_px(dpi, PIN_MIN_MEDIA_PIXELS).max(8)` per axis; ceilings are
/// what the room leaves past the pinned opposite edge (whole room on a free axis), uncapped for
/// `edge.top` while the box is already above `room.top` (`top_is_past_the_room`). A box already
/// off `room` on an axis keeps its old line on that axis; `apply_pin_drag` still keeps it
/// on-display via `clamp_pinned_box`. Output converts the media box to the window box via
/// `pinned_window_box_of` (unchanged for overlay, else content + caption above + transport below).
pub(super) fn resize_pinned_content(
    space: PinSpace,
    edge: PinResize,
    dx: i32,
    dy: i32,
    dpi: u32,
    frame: PinFrame,
) -> ScreenRegion {
    let PinSpace {
        content,
        room,
        overlay,
        transport,
        caption,
    } = space;
    let start_width = (content.2 - content.0).max(1);
    let start_height = (content.3 - content.1).max(1);

    let floor = logical_px(dpi, PIN_MIN_MEDIA_PIXELS).max(8);

    // Ceiling per axis: a dragged edge is limited by the room reach past the pinned opposite
    // edge; an axis the hand is not on may use the whole room extent. Placement below slides a
    // box that cannot stay centred along that axis instead of refusing the drag.
    let (to_the_left, to_the_right) = (content.0 - room.left, room.right - content.2);
    let (above, below) = (content.1 - room.top, room.bottom - content.3);
    // GOTCHA: when the box is already above `room.top` and the top edge is dragged, the negative
    // `above` would clamp height below the box's own; drop the top ceiling while outside so the
    // pull grows the box instead of shrinking it.
    let top_is_past_the_room = edge.top && above < 0;

    let to_grow = if edge.left {
        start_width + to_the_left
    } else if edge.right {
        start_width + to_the_right
    } else {
        room.right - room.left
    };
    let to_grow_up = if top_is_past_the_room {
        i32::MAX / 2
    } else if edge.top {
        start_height + above
    } else if edge.bottom {
        start_height + below
    } else {
        room.bottom - room.top
    };

    let ceiling = (
        to_grow.clamp(floor, (room.right - room.left).max(floor)),
        to_grow_up.clamp(
            floor,
            if top_is_past_the_room {
                i32::MAX / 2
            } else {
                (room.bottom - room.top).max(floor)
            },
        ),
    );

    // Requested size: start size plus pointer travel, sign flipped for left/top edges (moving the
    // pointer away from the pinned opposite edge grows the box).
    let wanted = (
        start_width + if edge.left { -dx } else { dx },
        start_height + if edge.top { -dy } else { dy },
    );

    let (width, height) = if frame == PinFrame::Free {
        (
            wanted.0.clamp(floor, ceiling.0),
            wanted.1.clamp(floor, ceiling.1),
        )
    } else {
        let aspect = start_width as f64 / start_height as f64;

        // Shaped helpers: clamp the driven axis to [floor, ceiling], derive the other from
        // `aspect` and clamp it too, then re-derive the driven axis from the clamped other — both
        // axes end within [floor, ceiling]; aspect holds unless the final ceiling clamp binds.
        let from_width = |width: f64| -> (f64, f64) {
            let width = width.clamp(floor as f64, ceiling.0 as f64);
            let height = (width / aspect).clamp(floor as f64, ceiling.1 as f64);
            (height * aspect, height)
        };
        let from_height = |height: f64| -> (f64, f64) {
            let height = height.clamp(floor as f64, ceiling.1 as f64);
            let width = (height * aspect).clamp(floor as f64, ceiling.0 as f64);
            (width, width / aspect)
        };

        let (width, height) = match (edge.horizontal(), edge.vertical()) {
            (true, false) => from_width(wanted.0 as f64),
            (false, true) => from_height(wanted.1 as f64),
            _ => {
                // GOTCHA (corner jump): compare the width-driven and height-driven candidates
                // before any room clamp — comparing after clips them differently and makes a
                // corner pulled along a room edge alternate between two boxes.
                let (by_width, by_height) = (
                    (wanted.0 as f64, wanted.0 as f64 / aspect),
                    (wanted.1 as f64 * aspect, wanted.1 as f64),
                );
                let error = |(width, height): (f64, f64)| {
                    (width - wanted.0 as f64).powi(2) + (height - wanted.1 as f64).powi(2)
                };
                let (width, height) = if error(by_width) <= error(by_height) {
                    by_width
                } else {
                    by_height
                };

                // Room answer for the chosen corner box: one uniform share scales both sides
                // (aspect preserved), so the box stops at the room edge rather than being squeezed
                // per axis.
                let share = (ceiling.0 as f64 / width.max(1.0))
                    .min(ceiling.1 as f64 / height.max(1.0))
                    .min(1.0);

                (width * share, height * share)
            }
        };

        (
            (width.round() as i32).clamp(floor, ceiling.0),
            (height.round() as i32).clamp(floor, ceiling.1),
        )
    };

    // Placement: `edge.left` pins the right edge (`content.2 - width`), `edge.right` pins the
    // left; otherwise centre on the old line clamped into room. GOTCHA: if the start box is
    // already off-room on that axis, keep its old line (`content.0`/`content.1`) — clamping a box
    // that fills the room collapses it onto `room.left`/`room.top`. Off-room boxes stay
    // on-display via `clamp_pinned_box` in `apply_pin_drag`.
    let off_the_room_horizontally = content.0 < room.left || content.2 > room.right;
    let off_the_room_vertically = content.1 < room.top || content.3 > room.bottom;

    let left = if edge.left {
        content.2 - width
    } else if edge.right || off_the_room_horizontally {
        content.0
    } else {
        (content.0 + (start_width - width) / 2)
            .clamp(room.left, (room.right - width).max(room.left))
    };
    let top = if edge.top {
        content.3 - height
    } else if edge.bottom || off_the_room_vertically {
        content.1
    } else {
        (content.1 + (start_height - height) / 2)
            .clamp(room.top, (room.bottom - height).max(room.top))
    };

    // Convert the media box to the window box: `pinned_window_box_of` returns it unchanged for
    // overlay chrome, else media + caption above + transport below (the drag works in media
    // coordinates throughout and hands back window coordinates).
    pinned_window_box_of(
        (left, top, left + width, top + height),
        dpi,
        transport,
        overlay,
        caption,
    )
}
