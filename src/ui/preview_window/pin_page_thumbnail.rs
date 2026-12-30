//! Draws a pinned engine page into the pin through `DwmRegisterThumbnail` of the page window's
//! client area; the page window is an invisible, click-through DWM source, never a window in front
//! of the pin.
//!
//! WHY a DWM source and not the page window in front: a foreign window in front of the layered pin
//! lags a drag (a cross-process `SetWindowPos` lands after the pixels do), eats the press the pin's
//! own drag needs, and can raise itself over the band. The source instead is a desktop window at
//! `SOURCE_ALPHA` (1/255) with `WS_EX_TRANSPARENT`, lowered to `HWND_BOTTOM` once, placed at the
//! band once and only moved after that (`src/engines/webview_preview/host.rs::put_window`).
//!
//! The registration also makes the pin's taskbar hover show the page rather than a hole: the Shell
//! pictures a window from what the compositor composed for it, and a thumbnail composed into the pin
//! is part of that (live while the pin is up, last composed frame once it is put away). No screen
//! capture or iconic-bitmap road here — a layered window answers those with black (see
//! `src/ui/preview_window/pin_taskbar_mirror.rs`; film-road table in `ARCHITECTURE.md`).
//!
//! Destination is the pin itself; the caption over the band rides in a popup of its own
//! (`src/ui/preview_window/pin_chrome_strips.rs`) because the Shell composes a thumbnail over the
//! destination window's own content, child windows included. Cropping the source is not an option:
//! the Shell ignores `DWM_TNP_RECTSOURCE` here and flattens the page by the rows cut (measured).
//! Nothing is cropped or scaled: destination = band in pin client coordinates, source = the page's
//! whole client (`DWM_TNP_SOURCECLIENTAREAONLY`).
//!
//! A drag re-points nothing: the source's client is constant while it is the pin's picture (the one
//! placement, `Host::put_window`), and the band is in the pin's *client* coordinates, which move
//! with the pin, so a band moving on screen is the same rectangle handed to the Shell.

use super::*;

use std::sync::Mutex;

use crate::ui::preview_window::pin_trace::note_pin_trace;

use windows::Win32::Foundation::HWND;
use windows::Win32::Graphics::Dwm::{
    DwmRegisterThumbnail, DwmUnregisterThumbnail, DwmUpdateThumbnailProperties,
    DWM_THUMBNAIL_PROPERTIES, DWM_TNP_RECTDESTINATION, DWM_TNP_SOURCECLIENTAREAONLY,
    DWM_TNP_VISIBLE,
};

/// `(left, top, width, height)` in the client coordinates of the pin window the Shell draws into.
type Band = (i32, i32, i32, i32);

/// Standing registration state: the pin/page pair it was made for, the DWM registration handle and
/// the last band handed; `Held::NOTHING` while no page is drawn.
///
/// GOTCHA: a poisoned lock makes every road here return early without touching the registration.
static PAGE_THUMBNAIL: Mutex<Held> = Mutex::new(Held::NOTHING);

#[derive(Clone, Copy, PartialEq, Eq)]
struct Held {
    /// Pin window the Shell draws into.
    pin: isize,
    /// Page (source) window the Shell draws.
    page: isize,
    /// DWM thumbnail registration handle; `0` while none.
    registration: isize,
    /// Band last handed, in the pin's client coordinates; an identical band is not re-sent to the
    /// Shell (`the_page_was_placed`).
    shown: Option<Band>,
}

impl Held {
    const NOTHING: Self = Self {
        pin: 0,
        page: 0,
        registration: 0,
        shown: None,
    };
}

/// Draw the pin's page into it for the band `content` (screen coordinates `left, top, right,
/// bottom`), or release the registration where the pin has no page in its band.
///
/// Asked wherever the band moves or changes (`pin_lifecycle::place_pinned_siblings`). Cheap: no
/// page -> registration released; same pair and same band -> Shell told nothing, which is every
/// drag step because the destination rides the pin's client coordinates rather than the screen.
pub(super) fn the_page_was_placed(content: Option<ScreenRegion>) {
    let Some((pin, page, band)) = content.and_then(the_pair) else {
        let_registration_go("the pin has no page in its band");
        return;
    };

    let Ok(mut held) = PAGE_THUMBNAIL.lock() else {
        return;
    };

    // A registration belongs to one (pin, page) pair: another pin, or a page window the engine
    // replaced, drops the old registration and makes a new one rather than re-pointing it at a
    // window the Shell was never asked about.
    if held.registration != 0 && (held.pin != pin.0 as isize || held.page != page) {
        let registration = held.registration;
        *held = Held::NOTHING;
        let _ = unsafe { DwmUnregisterThumbnail(registration) };
    }
    held.pin = pin.0 as isize;
    held.page = page;

    // Registering against a page that has not presented yet makes the Shell picture the band with
    // the source's own default icon (stretched) until it does, so a new registration waits for
    // `pin_lifecycle::the_pins_page_is_on_the_screen`.
    //
    // A standing registration is never dropped for this: a walk between two pages keeps showing the
    // current page until the next commits (`engines::pdf_viewer::a_walk_between_documents_keeps_the_viewer`).
    if !registration_is_owed(
        held.registration == 0,
        pin_lifecycle::the_pins_page_is_on_the_screen(),
    ) {
        note_pin_trace!("page band: waiting for the page before it is registered");
        return;
    }

    if held.registration == 0 {
        match unsafe { DwmRegisterThumbnail(pin, HWND(page as *mut _)) } {
            Ok(registration) => held.registration = registration,
            Err(error) => {
                // The Shell refuses a source that has a window but has not presented yet. No retry
                // here: the next tick's `the_band_is_owed_a_page` sees `registration == 0` and
                // re-places (`src/ui/preview_window/event_loop.rs`).
                *held = Held::NOTHING;
                note_pin_trace!("page band: register refused {error:?}");
                return;
            }
        }
    }

    // Same band as last handed: the Shell is asked nothing; trace only.
    if held.shown == Some(band) {
        note_pin_trace!(
            "page band: unchanged {}x{}+{}+{}",
            band.2,
            band.3,
            band.0,
            band.1
        );
        return;
    }

    point_the_thumbnail(&mut held, band);
}

/// Point the registration at `band` (`DWM_TNP_RECTDESTINATION` + `DWM_TNP_SOURCECLIENTAREAONLY` +
/// `DWM_TNP_VISIBLE`) and record it; on Shell refusal drop the registration (`Held::NOTHING` +
/// unregister) and return `false` (see `the_page_was_placed`).
fn point_the_thumbnail(held: &mut Held, band: Band) -> bool {
    // Destination only, never a source crop (`DWM_TNP_RECTSOURCE` omitted): the Shell ignores the
    // crop and flattens the picture (module doc). Source = the page's whole client.
    let properties = DWM_THUMBNAIL_PROPERTIES {
        dwFlags: DWM_TNP_RECTDESTINATION | DWM_TNP_SOURCECLIENTAREAONLY | DWM_TNP_VISIBLE,
        rcDestination: RECT {
            left: band.0,
            top: band.1,
            right: band.0 + band.2,
            bottom: band.1 + band.3,
        },
        opacity: 255,
        fVisible: true.into(),
        // The page window is a browser popup; sampling its frame would draw the page shifted by the
        // frame's width, so only its client area is sampled.
        fSourceClientAreaOnly: true.into(),
        ..Default::default()
    };

    if let Err(error) = unsafe { DwmUpdateThumbnailProperties(held.registration, &properties) } {
        let registration = held.registration;
        *held = Held::NOTHING;
        let _ = unsafe { DwmUnregisterThumbnail(registration) };
        note_pin_trace!("page band: update refused {error:?}");
        return false;
    }
    held.shown = Some(band);

    let pin =
        unsafe { pin_film_thumbnail::client_size(HWND(held.pin as *mut _)) }.unwrap_or((0, 0));
    let source =
        unsafe { pin_film_thumbnail::client_size(HWND(held.page as *mut _)) }.unwrap_or((0, 0));
    note_pin_trace!(
        "page band: shown pin {:#x} client {}x{} page {:#x} client {}x{} dest {}x{}+{}+{}",
        held.pin,
        pin.0,
        pin.1,
        held.page,
        source.0,
        source.1,
        band.2,
        band.3,
        band.0,
        band.1
    );
    true
}

/// Whether the pin frames an engine page the Shell is not drawing into it: registration missing
/// (`0`), never pointed at a band (`shown == None`), or made for another pin/page pair.
///
/// Also the place that notices the page window went away: unregisters and returns `false` when
/// `webview_preview::showing_hwnd() == 0`, so no registration outlives the page window it drew.
///
/// WHY the tick asks: a refused registration is never retried by a stationary pin (no new
/// placement), so without this ask the band would stay empty. The loop calls
/// `place_pinned_siblings` when this is true (`src/ui/preview_window/event_loop.rs`; see
/// `pin_lifecycle::show_pinned_window` for the take-up).
pub(super) fn the_band_is_owed_a_page() -> bool {
    // The tick is what notices the page has gone; a registration left pointing at a dead handle
    // is a Shell resource nothing else would release.
    let page = webview_preview::showing_hwnd();
    if page == 0 {
        let_registration_go("the page window is gone");
        return false;
    }
    if pin_lifecycle::engine_page_in_the_band().is_none() {
        return false;
    }
    let Some(pin) = pin_real_window::real_pin_window() else {
        return false;
    };
    let Ok(held) = PAGE_THUMBNAIL.lock() else {
        return false;
    };
    held.registration == 0
        || held.shown.is_none()
        || held.pin != pin.0 as isize
        || held.page != page
}

/// Release any standing registration and clear all `Held` state (pin/page included); `reason` is
/// traced when a registration was actually released.
///
/// Callers: `pin_bubble::hide_pinned_siblings`, `pin_swap::take_down_pinned_media`.
pub(super) fn forget_the_page_thumbnail_because(reason: &str) {
    let_registration_go(reason);
}

/// Unregister `Held::registration` if nonzero and reset the record to `Held::NOTHING`; traces only
/// when a registration was actually released.
fn let_registration_go(reason: &str) {
    let Ok(mut held) = PAGE_THUMBNAIL.lock() else {
        return;
    };
    let registration = std::mem::replace(&mut *held, Held::NOTHING).registration;
    if registration != 0 {
        let _ = unsafe { DwmUnregisterThumbnail(registration) };
        note_pin_trace!("page thumbnail let go (reason={reason})");
    }
}

/// Resolve `(pin, page, band)` for `content`: `None` when no page window is showing
/// (`webview_preview::showing_hwnd() == 0`), no real pin window exists
/// (`pin_real_window::real_pin_window`), or either window's client geometry cannot be read
/// (`client_origin`/`client_size`).
fn the_pair(content: ScreenRegion) -> Option<(HWND, isize, Band)> {
    let page = webview_preview::showing_hwnd();
    if page == 0 {
        return None;
    }
    let pin = pin_real_window::real_pin_window()?;

    // Pin client origin and area are the coordinate space the band is placed in: a dragged pin
    // moves its client and the band together, so the handed rectangle does not move.
    let origin = unsafe { pin_film_thumbnail::client_origin(pin) }?;
    let client = unsafe { pin_film_thumbnail::client_size(pin) }?;

    Some((pin, page, the_band_in_the_client(content, origin, client)))
}

/// Convert `content` (screen `left, top, right, bottom`) into the pin client's
/// `(left, top, width, height)`, clamped to the client (`origin`/`client` in pixels; minimum 1x1).
/// A stale band from a display change becomes a rectangle inside the window rather than one
/// reaching past the surface the Shell samples.
fn the_band_in_the_client(content: ScreenRegion, origin: (i32, i32), client: (i32, i32)) -> Band {
    let (client_width, client_height) = (client.0.max(1), client.1.max(1));
    let left = (content.0 - origin.0).clamp(0, client_width);
    let top = (content.1 - origin.1).clamp(0, client_height);
    let right = (content.2 - origin.0).clamp(left, client_width);
    let bottom = (content.3 - origin.1).clamp(top, client_height);

    (left, top, (right - left).max(1), (bottom - top).max(1))
}

/// Whether the Shell is owed a registration this time: a new one (`held_registration_is_zero`)
/// waits for the page to be on screen (`page_is_on_the_screen`); a standing one is kept whatever
/// the answer is (see `the_page_was_placed`).
fn registration_is_owed(held_registration_is_zero: bool, page_is_on_the_screen: bool) -> bool {
    !held_registration_is_zero || page_is_on_the_screen
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A fresh registration waits for the page to be on screen; a standing one is kept (the Shell
    /// pictures a source that has presented nothing with its window's icon; see `registration_is_owed`).
    #[test]
    fn a_registration_waits_for_the_page_and_a_standing_one_is_kept() {
        assert!(
            !registration_is_owed(true, false),
            "a band with no picture behind it yet is no registration"
        );
        assert!(
            registration_is_owed(true, true),
            "and the page on the screen is the registration the band is owed"
        );
        assert!(
            registration_is_owed(false, false),
            "a standing registration is never dropped for a page that has not landed"
        );
        assert!(registration_is_owed(false, true), "nor for one that has");
    }

    /// The band is the same rectangle in the pin's client coordinates wherever the pin stands (band
    /// and client move together, so a drag re-points nothing), and never reaches past the client
    /// the Shell samples (`the_band_in_the_client`).
    #[test]
    fn a_band_is_the_same_rectangle_wherever_its_pin_stands() {
        let content = (500, 400, 1140, 700);
        let client = (500, 400, 640, 300);
        let placed = the_band_in_the_client(content, (500, 400), (client.2, client.3));
        assert_eq!(placed, (0, 0, 640, 300), "the band is the pin's own client");

        // Same pin carried 100 px each way: band and client moved together, so the handed
        // rectangle is unchanged.
        assert_eq!(
            the_band_in_the_client((600, 500, 1240, 800), (600, 500), (client.2, client.3)),
            placed,
            "a drag re-points nothing"
        );

        // Caption above the band: band is the rectangle below it in client units.
        assert_eq!(
            the_band_in_the_client((500, 428, 1140, 728), (500, 400), (640, 300)),
            (0, 28, 640, 272),
            "the chrome above the band is the pin's own pixels"
        );

        // Band left outside the window is clamped to the client, never sampled past the surface.
        assert_eq!(
            the_band_in_the_client((560, 400, 1180, 712), (500, 400), (640, 300)),
            (60, 0, 580, 300),
            "a band reaching past the client is cut to it"
        );
    }

    /// Registration state is keyed by `(pin, page)` and last band: an identical band is not re-sent,
    /// a changed band or pair is (`Held`; `the_page_was_placed`).
    #[test]
    fn a_pair_is_re_pointed_only_where_it_changed() {
        let held = Held {
            pin: 1,
            page: 2,
            registration: 3,
            shown: Some((0, 28, 640, 272)),
        };

        assert_eq!(held.shown, Some((0, 28, 640, 272)));
        assert_eq!((held.pin, held.page), (1, 2));
        assert!(
            held.shown != Some((0, 28, 640, 271)),
            "a band that changed size is a band to hand over again"
        );
        assert!(
            held.pin != 4,
            "a pin that changed is a registration made again"
        );
        assert!(
            held.page != 5,
            "a page that changed is a registration made again"
        );
    }

    /// A standing registration is released once the page window it drew is gone
    /// (`the_band_is_owed_a_page` answers `false` and clears `Held`).
    #[test]
    fn a_gone_page_window_lets_a_standing_registration_go() {
        if webview_preview::showing_hwnd() != 0 {
            return; // a page is on screen in this process: nothing to stand for its absence
        }
        let _room = super::super::tests::the_room_to_itself();
        if let Ok(mut held) = PAGE_THUMBNAIL.lock() {
            *held = Held {
                pin: 1,
                page: 2,
                registration: 0x1234,
                shown: Some((0, 0, 10, 10)),
            };
        }
        assert!(!the_band_is_owed_a_page());
        let held = PAGE_THUMBNAIL.lock().expect("page thumbnail state");
        assert_eq!(
            held.registration, 0,
            "a gone page window leaves no registration standing"
        );
        assert_eq!((held.pin, held.page, held.shown), (0, 0, None));
    }
}
