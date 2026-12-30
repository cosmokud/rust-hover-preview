//! What a taskbar button's hover shows of the pin.
//!
//! The Shell draws a window's hover from its live DWM composition; a minimized window's is the last
//! frame it cached on the way down. Neither shows the pin unless a window of the pin's wears the button
//! or the button's stand-in is given the pin through a DWM thumbnail (`DwmRegisterThumbnail`):
//! CONTRACT: the stand-in mirrors one window of the pin's, so the hover is the picture the Shell would
//! draw had the pin itself worn the button, and a film moves without this app drawing a frame.
//!
//! Which window is mirrored is `mirror_source`'s answer: a kind whose picture lives in another window
//! (`MediaType::draws_in_a_window_of_its_own`) mirrors only that one — `webview_preview::showing_hwnd`
//! for engine kinds, `VIDEO_HWND` otherwise (player, f3d model) — else the first visible of
//! `[VIDEO_HWND, webview_preview::showing_hwnd, PREVIEW_HWND]`. On own-window pins the pin's window is
//! chrome around those siblings (`pin_lifecycle::place_pinned_siblings`). An audio pin is pictured by
//! the pin's own window, where its card is drawn; the hover's three transport buttons
//! (`pin_taskbar_buttons`) sit beside that picture and do not replace it.
//!
//! INVARIANT: a mirror is registered once per (source handle, source process, client box) triple and
//! left alone until one of the three changes (`PinMirror::already_shows`, `sync_pin_mirror`): a moving
//! mirror costs three comparisons a tick and no Shell calls.
//!
//! GOTCHA: a minimized button's hover is not a mirror — the thumbnail is composed over the stand-in
//! only while it is up and dies with the window. The stand-in is made with `DWMWA_HAS_ICONIC_BITMAP`
//! (`pin_taskbar::supply_the_stills_of_this_window`) and its iconic still is answered from
//! `PIN_PICTURE` (a capture taken before the pin's windows leave the screen, or from `CURRENT_MEDIA`;
//! see `take_the_pin_picture`, `answer_the_thumbnail_request`). Without one the Shell uses the icon.
//!
//! The other windows that wear a button (a film host, or the pin's own window on non-film kinds) are
//! pictured by themselves through `capture_window_pixels`
//! (`pin_film_host::keep_the_pins_picture_for_the_taskbar`), never the desktop DC; the caller names the
//! window.
//!
//! shortcut: the preview window is layered, and a layered window's composition cannot be asked without
//! reading the screen. If a hover ever comes up empty, draw the pin's own layered DIB into the stand-in
//! instead (`surfaces::layered_surface_pixels`, `src/ui/preview_window/paint.rs::render_layered_preview`).

use super::*;

use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, RECT};
use windows::Win32::Graphics::Dwm::{
    DwmFlush, DwmInvalidateIconicBitmaps, DwmRegisterThumbnail, DwmSetIconicLivePreviewBitmap,
    DwmSetIconicThumbnail, DwmUnregisterThumbnail, DwmUpdateThumbnailProperties,
    DWM_THUMBNAIL_PROPERTIES, DWM_TNP_RECTDESTINATION, DWM_TNP_SOURCECLIENTAREAONLY,
    DWM_TNP_VISIBLE,
};
use windows::Win32::Graphics::Gdi::{SetBrushOrgEx, SetStretchBltMode, StretchBlt, HALFTONE};
use windows::Win32::UI::WindowsAndMessaging::{GetClientRect, IsWindow, IsWindowVisible};

/// UNIT: pixels, longest side (`mirror_size`). WHY: the Shell draws a hover at its own size whatever
/// the source holds; 640 covers 300%-scale thumbnails and non-widescreen pins.
const PIN_MIRROR_MAX_PIXELS: i32 = 640;

/// Largest stored pin-picture box: 1920x1080. UNIT: pixels.
///
/// `WM_DWMSENDICONICTHUMBNAIL` asks carry the Shell's own bound and `DwmSetIconicLivePreviewBitmap`
/// needs at most the client area; `thumbnail_size` fits each ask. WHY: taskbar previews draw a few
/// hundred pixels wide (even at 300%), while a 4K pin's ~33 MB frame must not be kept between
/// collapse and the next pin. A picture inside the box is kept pixel for pixel.
const PIN_PICTURE_MAX_WIDTH: i32 = 1920;
const PIN_PICTURE_MAX_HEIGHT: i32 = 1080;

/// The stand-in's mirror: source window, source process, client box and DWM registration handle.
/// INVARIANT: kept as one value (new source = new registration, new box = resized stand-in); the
/// fields must never disagree.
static PIN_MIRROR: Mutex<PinMirror> = Mutex::new(PinMirror::NOTHING);

/// What the stand-in is showing; `PinMirror::NOTHING` while nothing is mirrored.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
struct PinMirror {
    /// Source window handle as `isize`, or 0 while nothing is mirrored.
    source: isize,
    /// Owning process of `source`. GOTCHA: HWNDs are reused — a player relaunched within one tick can
    /// get the same handle; the pid tells the new window from the registered one (`window_process`).
    source_process: u32,
    /// Wanted stand-in client size (`mirror_size` output) the destination is measured in.
    client: (i32, i32),
    /// `DwmRegisterThumbnail` handle, or 0.
    thumbnail: isize,
}

impl PinMirror {
    /// Nothing mirrored: no source, no registration, and the 1x1 square the stand-in is created in.
    const NOTHING: Self = Self {
        source: 0,
        source_process: 0,
        client: (1, 1),
        thumbnail: 0,
    };

    /// True iff the mirror already records this (source, process, client box): the per-tick check.
    fn already_shows(&self, source: isize, source_process: u32, client: (i32, i32)) -> bool {
        self.source == source && self.source_process == source_process && self.client == client
    }
}

/// Sync the stand-in's DWM mirror with the pin's source; called each preview-loop tick
/// (`src/ui/preview_window/event_loop.rs`) and by `keep_the_pin_for_the_taskbar` before collapse.
/// CONTRACT: Shell calls happen only when `PinMirror::already_shows` is false (three comparisons a
/// tick otherwise).
///
/// INVARIANT: no visible source (`mirror_source` -> `None`) or no client area leaves the existing
/// mirror, registration and box untouched — a picture once taken is the picture to hold. WHY: settling
/// against a gone window would unregister and resize the stand-in to 1x1, so a collapse on those roads
/// (display/DPI change, relaunch, swap) would minimize a 1x1 stand-in with no box for the stored still.
pub(super) fn sync_pin_mirror(kind: Option<MediaType>) {
    let Some(hwnd) = pin_taskbar::showing_taskbar_window() else {
        return;
    };

    // No pin window on screen to picture: leave the mirror and its box untouched.
    let Some(source) = mirror_source(kind) else {
        return;
    };

    // SAFETY: `mirror_source` returned a window that passed `IsWindow`/`IsWindowVisible`; reads its pid.
    let process = unsafe { window_process(source) };

    // SAFETY: read-only `GetClientRect`; `None` when gone keeps the picture already taken.
    let Some(area) = (unsafe { client_size(source) }) else {
        return;
    };
    let client = mirror_size(area);

    let Ok(mut mirror) = PIN_MIRROR.lock() else {
        return;
    };

    if mirror.already_shows(source.0 as isize, process, client) {
        return;
    }

    // SAFETY: `hwnd` is the stand-in, `source` a live pin window, `mirror` is `PIN_MIRROR`'s guarded state.
    unsafe { settle_mirror(hwnd, &mut mirror, source, process, client) };
}

/// Take the mirror down when the stand-in hides or is destroyed (`pin_taskbar::hide_pin_taskbar`,
/// `close_pin_taskbar`). WHY: a registration behind a hidden window is still drawn by the Shell and
/// leaks Shell resources per pin; unregister and reset happen in one lock hold.
pub(super) fn stop_pin_mirror() {
    let Ok(mut mirror) = PIN_MIRROR.lock() else {
        return;
    };

    if mirror.thumbnail == 0 {
        return;
    }

    // SAFETY: this module's own live registration, cleared in the same lock hold.
    let _ = unsafe { DwmUnregisterThumbnail(mirror.thumbnail) };
    *mirror = PinMirror::NOTHING;
}

/// Keep the pin in its taskbar button: capture the still before the pin's windows leave the screen.
/// ORDER: `pin_taskbar::show_pin_taskbar_mirroring` -> `sync_pin_mirror` -> `take_the_pin_picture` ->
/// `DwmFlush`. Sole production caller: `pin_bubble::collapse_pin_to_at` (`PinMinimizeTo::Taskbar`,
/// before `hide_pinned_windows`): an off-screen window captures nothing.
pub(super) unsafe fn keep_the_pin_for_the_taskbar() {
    pin_taskbar::show_pin_taskbar_mirroring();
    sync_pin_mirror(current_media_type());
    take_the_pin_picture();
    let _ = DwmFlush();
}

/// Capture `PIN_PICTURE` before hiding windows on a collapse into the bubble, so a later
/// `pin_bubble::bubble_to_taskbar` has the pin's real aspect and content to fit the stand-in to.
pub(super) fn capture_pin_picture_before_collapse() {
    take_the_pin_picture();
}

/// Bubble -> taskbar: resize the stand-in's client area to the stored `PIN_PICTURE`'s aspect
/// (`mirror_size`) and mark iconic stills out of date so the Shell re-asks.
/// CONTRACT: never captures or adopts the bubble HWND (`pin_bubble::bubble_to_taskbar` hides it first;
/// `mirror_source` refuses a showing bubble). No stored picture -> box untouched. Records the box in
/// `PIN_MIRROR.client`; creates the stand-in if absent (`pin_taskbar::pin_taskbar_window`).
pub(super) unsafe fn prepare_stand_in_for_taskbar_from_bubble() {
    let size = PIN_PICTURE
        .lock()
        .ok()
        .and_then(|p| p.as_ref().map(|pic| (pic.width as i32, pic.height as i32)));
    let Some(hwnd) = pin_taskbar::pin_taskbar_window() else {
        return;
    };
    if let Some(size) = size {
        let client = mirror_size(size);
        unsafe { fit_mirror_window(hwnd, client) };
        if let Ok(mut mirror) = PIN_MIRROR.lock() {
            mirror.client = client;
        }
    }
    the_stills_are_out_of_date(hwnd);
}

/// Re-sync `PIN_PICTURE` with the standing pin's media and tell DWM the stills are out of date.
/// CONTRACT: called after a media install into `CURRENT_MEDIA`
/// (`src/ui/preview_window/pin_install.rs::install_pinned_media`). Collapsed
/// (`pin_model::pin_is_collapsed`) -> rebuild from `current_media_pin_picture`; otherwise clear it (a
/// live pin's hover comes from the mirror). Invalidates iconic bitmaps on the showing stand-in, film
/// host and real pin window (`the_stills_are_out_of_date`).
pub(super) fn invalidate_or_refresh_pin_picture() {
    let refreshed = if pin_is_collapsed() {
        current_media_pin_picture()
    } else {
        None
    };

    if let Ok(mut picture) = PIN_PICTURE.lock() {
        *picture = refreshed;
    }

    if let Some(hwnd) = pin_taskbar::showing_taskbar_window() {
        the_stills_are_out_of_date(hwnd);
    }
    if let Some(host) = pin_film_host::film_host() {
        the_stills_are_out_of_date(host);
    }
    if let Some(pin) = pin_real_window::real_pin_window() {
        the_stills_are_out_of_date(pin);
    }
}

/// The still a put-away pin's taskbar button holds, handed to the Shell by
/// `answer_the_thumbnail_request` and `answer_a_live_preview_ask`. WHY not a mirror: the Shell draws a
/// down window's hover from the app's bitmap, and a DWM thumbnail is only composed over the stand-in
/// (see this module's header).
struct PinPicture {
    /// BGRA pixels, top-down, `width * height * 4` bytes; `thumbnail_bitmap` forces alpha 255.
    pixels: Vec<u8>,
    width: u32,
    height: u32,
}

/// The one stored still handed to the Shell on every iconic ask (`answer_the_thumbnail_request`).
/// Behind a `Mutex` (not a thread-local): the store (collapse, media install) and the Shell's ask are
/// different call paths and the Shell asks at a time of its own choosing.
static PIN_PICTURE: Mutex<Option<PinPicture>> = Mutex::new(None);

/// Capture the pin's still into `PIN_PICTURE` while a pin window is still on screen, if there is one.
///
/// CONTRACT: with a visible source (`mirror_source`), captures it through `take_the_picture_of`
/// (per-window `PrintWindow`, in-memory surface or `CURRENT_MEDIA`; never the desktop DC), a failed
/// capture keeping the stored picture; with no visible source, stores `current_media_pin_picture()`
/// when in-process media has a frame (works hidden/collapsed), else returns. Invalidates the showing
/// stand-in's iconic bitmaps. Callers: `keep_the_pin_for_the_taskbar`,
/// `capture_pin_picture_before_collapse`. WHY: a down window's iconic still is the app's bitmap, not
/// the stand-in's composition (a mirror dies with the window); the Shell's fallback is the window icon.
fn take_the_pin_picture() {
    if let Some(source) = mirror_source(current_media_type()) {
        take_the_picture_of(source);
    } else if let Some(picture) = current_media_pin_picture() {
        if let Ok(mut held) = PIN_PICTURE.lock() {
            *held = Some(picture);
        }
    } else {
        return;
    }

    // Tell the Shell its cached still is stale so it re-asks the next time the button is looked at.
    let Some(hwnd) = pin_taskbar::showing_taskbar_window() else {
        return;
    };

    the_stills_are_out_of_date(hwnd);
}

/// Fit captured BGRA pixels inside the 1920x1080 `PIN_PICTURE` box, aspect preserved
/// (`thumbnail_size`); `None` for zero dimensions or a buffer shorter than `width * height * 4`.
/// CONTRACT: truncates a longer buffer; a picture inside the box is kept unchanged. UNIT: `w * h * 4`.
fn pin_picture_within_the_shells_box(
    mut pixels: Vec<u8>,
    width: u32,
    height: u32,
) -> Option<PinPicture> {
    if width == 0 || height == 0 {
        return None;
    }
    let expected = width as usize * height as usize * 4;
    if pixels.len() < expected {
        return None;
    }
    pixels.truncate(expected);

    let (out_width, out_height) = thumbnail_size(
        (PIN_PICTURE_MAX_WIDTH, PIN_PICTURE_MAX_HEIGHT),
        (width, height),
    )?;
    if (out_width, out_height) != (width, height) {
        pixels = resize_bgra_pixels(&pixels, width, height, out_width, out_height);
    }

    Some(PinPicture {
        pixels,
        width: out_width,
        height: out_height,
    })
}

/// Fit `pixels` into the `PIN_PICTURE` box and store them; no-op for an unusable frame.
fn store_pin_picture(pixels: Vec<u8>, width: u32, height: u32) {
    let Some(picture) = pin_picture_within_the_shells_box(pixels, width, height) else {
        return;
    };
    if let Ok(mut held) = PIN_PICTURE.lock() {
        *held = Some(picture);
    }
}

/// True iff any BGRA pixel has non-zero R, G or B; guards against blank D3D/PrintWindow frames.
fn pixels_are_non_black(pixels: &[u8]) -> bool {
    pixels
        .as_chunks::<4>()
        .0
        .iter()
        .any(|px| (px[0] | px[1] | px[2]) != 0)
}

/// The still `CURRENT_MEDIA`'s frame makes, resampled straight into the 1920x1080 box from an opaque
/// frame's BGRA bytes (`resize_bgra_pixels`). CONTRACT: `None` for `Video`, `EngineSvg`, `EngineFont`,
/// `Model`, `Loading`, full-mode `Pdf` (`the_pinned_document_is_full`) and zero/short frames.
/// WHY the fast path: `compose_preview_pixels_into` copies an opaque frame verbatim, so the full-size
/// copy is skipped; a transparent frame still composes its backdrop first (`current_media_pixels`).
/// The skipped path cost two extra frame-sized buffers on a 24 MP pin (copy + `image::imageops::resize`
/// float intermediate).
fn current_media_pin_picture() -> Option<PinPicture> {
    let guard = CURRENT_MEDIA.lock().ok()?;
    let media = guard.as_ref()?;
    if matches!(
        media.media_type,
        MediaType::Video
            | MediaType::EngineSvg
            | MediaType::EngineFont
            | MediaType::Model
            | MediaType::Loading
    ) {
        return None;
    }
    if media.media_type == MediaType::Pdf && the_pinned_document_is_full() {
        return None;
    }

    let width = media.current_width();
    let height = media.current_height();
    let expected = width as usize * height as usize * 4;
    let src = media.current_pixels();
    if width == 0 || height == 0 || src.len() < expected {
        return None;
    }
    let (out_width, out_height) = thumbnail_size(
        (PIN_PICTURE_MAX_WIDTH, PIN_PICTURE_MAX_HEIGHT),
        (width, height),
    )?;

    if media.current_frame_is_opaque() {
        let pixels = if (out_width, out_height) == (width, height) {
            src[..expected].to_vec()
        } else {
            resize_bgra_pixels(&src[..expected], width, height, out_width, out_height)
        };
        return Some(PinPicture {
            pixels,
            width: out_width,
            height: out_height,
        });
    }

    drop(guard);
    let (pixels, width, height) = current_media_pixels()?;
    pin_picture_within_the_shells_box(pixels, width, height)
}

/// Composite `CURRENT_MEDIA`'s in-process frame over `preview_background` into opaque BGRA; never
/// touches the screen DC, so it works while hidden or collapsed. CONTRACT: `None` for the kinds
/// `current_media_pin_picture` excludes and zero/short frames; alpha forced 255. UNIT: `w * h * 4`.
fn current_media_pixels() -> Option<(Vec<u8>, u32, u32)> {
    let guard = CURRENT_MEDIA.lock().ok()?;
    let media = guard.as_ref()?;
    if matches!(
        media.media_type,
        MediaType::Video
            | MediaType::EngineSvg
            | MediaType::EngineFont
            | MediaType::Model
            | MediaType::Loading
    ) {
        return None;
    }
    if media.media_type == MediaType::Pdf && the_pinned_document_is_full() {
        return None;
    }

    let width = media.current_width();
    let height = media.current_height();
    let expected = width as usize * height as usize * 4;
    let src = media.current_pixels();
    if width == 0 || height == 0 || src.len() < expected {
        return None;
    }

    let mut out = vec![0u8; expected];
    let background = preview_background(media.media_type);
    compose_preview_pixels_into(
        &src[..expected],
        width,
        height,
        background,
        media.current_frame_is_opaque(),
        &mut out,
    );
    for px in out.as_chunks_mut::<4>().0 {
        px[3] = 255;
    }
    Some((out, width, height))
}

/// Capture `source` per-window or from this app's own memory; never calls `GetDC(NULL)` (the desktop
/// DC), so overlapping windows are never captured. ORDER: film host -> adopted player/model source
/// (`the_source_window`), host, `current_media_pixels`; own preview/real pin window -> engine page
/// then `PrintWindow(source)` for engine/full-PDF kinds, else layered surface -> `current_media_pixels`
/// -> `PrintWindow` (blank accepted only with no prior `PIN_PICTURE`); other HWND -> `PrintWindow`,
/// blank rejected. UNIT: BGRA `w*h*4` bytes (alpha forced to 255 in `thumbnail_bitmap` /
/// `current_media_pixels`).
fn capture_window_pixels(source: HWND) -> Option<(Vec<u8>, u32, u32)> {
    // 1. Film host: capture the adopted player/model window, not the black host backdrop.
    if pin_film_host::film_host() == Some(source) {
        if let Some(player) = pin_film_thumbnail::the_source_window() {
            if let Some((pixels, w, h)) = surfaces::print_window_pixels(player) {
                if pixels_are_non_black(&pixels) {
                    return Some((pixels, w, h));
                }
            }
        }
        // Fallback: the host itself (e.g. a painted cover or solid fill in tests), still no desktop DC.
        if let Some((pixels, w, h)) = surfaces::print_window_pixels(source) {
            if pixels_are_non_black(&pixels) {
                return Some((pixels, w, h));
            }
        }
        return current_media_pixels().filter(|(p, _, _)| pixels_are_non_black(p));
    }

    let is_own_preview = source.0 as isize == PREVIEW_HWND.load(Ordering::SeqCst)
        || pin_real_window::real_pin_window() == Some(source);

    // 2. Own preview/pin window: prefer the in-memory layered surface or media buffer over PrintWindow.
    if is_own_preview {
        let kind = current_media_type();
        let is_engine_or_full_pdf = kind.is_some_and(|k| {
            k.is_engine() || (k == MediaType::Pdf && the_pinned_document_is_full())
        });
        if is_engine_or_full_pdf {
            let engine = HWND(webview_preview::showing_hwnd() as *mut _);
            if let Some(engine) = on_the_screen(engine) {
                if let Some((pixels, w, h)) = surfaces::print_window_pixels(engine) {
                    if pixels_are_non_black(&pixels) {
                        return Some((pixels, w, h));
                    }
                }
            }
            return surfaces::print_window_pixels(source)
                .filter(|(p, _, _)| pixels_are_non_black(p));
        }

        if let Some((pixels, w, h)) = surfaces::layered_surface_pixels(source.0 as isize) {
            if pixels_are_non_black(&pixels) {
                return Some((pixels, w, h));
            }
        }
        if let Some(media) = current_media_pixels() {
            return Some(media);
        }
        if let Some((pixels, w, h)) = surfaces::print_window_pixels(source) {
            // Blank PrintWindow is accepted only while no picture is stored, so re-capture never stores black.
            let has_prior = PIN_PICTURE.lock().ok().is_some_and(|p| p.is_some());
            if pixels_are_non_black(&pixels) || !has_prior {
                return Some((pixels, w, h));
            }
        }
        return None;
    }

    // 3. Any other HWND (standalone player, WebView2): offscreen PrintWindow only; reject blank frames.
    let (pixels, w, h) = surfaces::print_window_pixels(source)?;
    if pixels_are_non_black(&pixels) {
        Some((pixels, w, h))
    } else {
        None
    }
}

/// Capture the picture `source` is showing into `PIN_PICTURE`, to hand to the Shell as a taskbar
/// button's still. CONTRACT: reads this app's in-memory surface/media or per-window `PrintWindow`
/// (`PW_CLIENTONLY | PW_RENDERFULLCONTENT`), never the desktop DC (`GetDC(NULL)`), so overlapping
/// windows never appear. No-op when `capture_window_pixels` finds nothing.
pub(super) fn take_the_picture_of(source: HWND) {
    let Some((pixels, width, height)) = capture_window_pixels(source) else {
        return;
    };
    store_pin_picture(pixels, width, height);
}

#[cfg(test)]
static ICONIC_BITMAPS_INVALIDATED: AtomicU32 = AtomicU32::new(0);

#[cfg(test)]
pub(super) fn iconic_bitmaps_invalidated() -> u32 {
    ICONIC_BITMAPS_INVALIDATED.load(Ordering::SeqCst)
}

/// Tell the Shell that `button`'s iconic stills are stale (`DwmInvalidateIconicBitmaps`) so it re-asks
/// this app's picture when the button is next looked at. SAFETY: `button` is this app's window that
/// supplies its own stills (`pin_taskbar::supply_the_stills_of_this_window`).
pub(super) fn the_stills_are_out_of_date(button: HWND) {
    #[cfg(test)]
    ICONIC_BITMAPS_INVALIDATED.fetch_add(1, Ordering::SeqCst);
    // SAFETY: the window is this app's own; the call only renews its stills.
    let _ = unsafe { DwmInvalidateIconicBitmaps(button) };
}

/// Drop the stored still (`PIN_PICTURE`). Called when the button goes away
/// (`pin_taskbar::close_pin_taskbar`), the pin ends (`pin_lifecycle` hide-pin teardown), the film host
/// is torn down (`pin_film_host::take_down_the_pin_film_host`), and when a pin comes back live
/// (`pin_film_host::bring_the_film_back`, `pin_bubble` restore) so a live hover is not frozen to it.
pub(super) fn forget_the_pin_picture() {
    if let Ok(mut picture) = PIN_PICTURE.lock() {
        *picture = None;
    }
}

/// Answer `WM_DWMSENDICONICTHUMBNAIL` for a down button with `PIN_PICTURE` fitted into `requested`.
/// CONTRACT: the Shell asks only while showing an iconic representation (pin put away into the
/// taskbar; minimized film host or own-window pin) because `pin_taskbar::
/// supply_the_stills_of_this_window` set `DWMWA_HAS_ICONIC_BITMAP`. No picture, or a size/bitmap that
/// cannot be made, means no `DwmSetIconicThumbnail` call and the button keeps the Shell's default window
/// icon. `thumbnail_size` never exceeds either side of `requested`. SAFETY: `hwnd` is this app's
/// window supplying its own stills, called from its window procedure; `requested` is `(width, height)`
/// pixels from `answer_a_thumbnail_ask`.
pub(super) unsafe fn answer_the_thumbnail_request(hwnd: HWND, requested: (i32, i32)) {
    let Ok(picture) = PIN_PICTURE.lock() else {
        return;
    };
    let Some(picture) = picture.as_ref() else {
        return;
    };

    let Some((width, height)) = thumbnail_size(requested, (picture.width, picture.height)) else {
        return;
    };
    let Some(bitmap) = thumbnail_bitmap(picture, width, height) else {
        return;
    };

    // SAFETY: `bitmap` is this call's own `DibSurface` bitmap, `hwnd` the ask's window; the Shell copies
    // the pixels, so it is dropped with this call's surface rather than kept (`DibSurface`).
    if unsafe { DwmSetIconicThumbnail(hwnd, bitmap.bitmap(), 0) }.is_ok() {
        #[cfg(test)]
        THUMBNAILS_HANDED_OVER.fetch_add(1, Ordering::SeqCst);
    }
}

/// Count of thumbnails handed to the Shell this run: what the Shell draws with them is not
/// observable, so tests assert this half of the still road (see `answer_the_thumbnail_request`).
#[cfg(test)]
static THUMBNAILS_HANDED_OVER: AtomicU32 = AtomicU32::new(0);

/// Test reader for `THUMBNAILS_HANDED_OVER`.
#[cfg(test)]
pub(super) fn thumbnails_handed_over() -> u32 {
    THUMBNAILS_HANDED_OVER.load(Ordering::SeqCst)
}

/// Decode `WM_DWMSENDICONICTHUMBNAIL`'s `lparam` and answer with `PIN_PICTURE`: high word = widest
/// thumbnail the Shell takes, low word = tallest. One helper because three window classes answer it
/// alike: the stand-in (`pin_taskbar_proc`), the film host (`pin_film_host` proc) and the preview /
/// real pin window (`window_proc`). SAFETY: `hwnd` is this app's window supplying its own stills,
/// called from its window procedure.
pub(super) unsafe fn answer_a_thumbnail_ask(hwnd: HWND, lparam: LPARAM) -> LRESULT {
    let asked = lparam.0 as u32;
    let requested = ((asked >> 16) as i32, (asked & 0xFFFF) as i32);
    unsafe { answer_the_thumbnail_request(hwnd, requested) };
    LRESULT(0)
}

/// Answer `WM_DWMSENDICONICLIVEPREVIEWBITMAP` (live preview / Aero Peek on an iconic button) with
/// `PIN_PICTURE` fitted to the client area (own size if unavailable or <= 1 px). SAFETY: `hwnd` is
/// this app's window supplying its own stills, called from its window procedure.
pub(super) unsafe fn answer_a_live_preview_ask(hwnd: HWND) -> LRESULT {
    let Ok(picture) = PIN_PICTURE.lock() else {
        return LRESULT(0);
    };
    let Some(picture) = picture.as_ref() else {
        return LRESULT(0);
    };

    let requested = unsafe { client_size(hwnd) }
        .filter(|&(w, h)| w > 1 && h > 1)
        .unwrap_or((picture.width as i32, picture.height as i32));
    let Some((width, height)) = thumbnail_size(requested, (picture.width, picture.height)) else {
        return LRESULT(0);
    };
    let Some(bitmap) = thumbnail_bitmap(picture, width, height) else {
        return LRESULT(0);
    };

    let _ = unsafe { DwmSetIconicLivePreviewBitmap(hwnd, bitmap.bitmap(), None, 0) };
    LRESULT(0)
}

/// Test reader: `PIN_PICTURE` as `(pixels, width, height)`.
#[cfg(test)]
pub(super) fn the_pin_picture() -> Option<(Vec<u8>, u32, u32)> {
    let picture = PIN_PICTURE.lock().ok()?;
    let picture = picture.as_ref()?;
    Some((picture.pixels.clone(), picture.width, picture.height))
}

/// Aspect-preserving thumbnail size for `picture` inside `requested`; never upscales or exceeds either
/// requested side. CONTRACT: `None` when a requested side <= 0; picture sides clamp to >= 1; rounds to
/// nearest and clamps to `1..=requested`. A smaller picture keeps its own size. UNIT: pixels.
fn thumbnail_size(requested: (i32, i32), picture: (u32, u32)) -> Option<(u32, u32)> {
    let (asked_width, asked_height) = requested;
    if asked_width <= 0 || asked_height <= 0 {
        return None;
    }

    let (asked_width, asked_height) = (asked_width as u32, asked_height as u32);
    let (width, height) = (picture.0.max(1), picture.1.max(1));
    if width <= asked_width && height <= asked_height {
        return Some((width, height));
    }

    let share = (asked_width as f64 / width as f64).min(asked_height as f64 / height as f64);
    let out_w = ((width as f64 * share).round() as u32).clamp(1, asked_width);
    let out_h = ((height as f64 * share).round() as u32).clamp(1, asked_height);
    Some((out_w, out_h))
}

/// The opaque bitmap handed to the Shell: `picture` scaled into `width` x `height`.
/// INVARIANT: `picture.pixels` is exactly `picture.width * picture.height * 4` BGRA bytes (the raw
/// copy trusts it). CONTRACT: `None` on surface creation or `StretchBlt` failure; the `DibSurface` is
/// this call's own and the Shell copies it (`src/text/text_paint.rs::DibSurface::bitmap`).
fn thumbnail_bitmap(picture: &PinPicture, width: u32, height: u32) -> Option<DibSurface> {
    let source = DibSurface::create(picture.width, picture.height)?;

    // SAFETY: the surface is this call's, at the picture's exact size; nothing aliases its bits.
    unsafe {
        std::ptr::copy_nonoverlapping(picture.pixels.as_ptr(), source.bits(), picture.pixels.len());
    }

    let target = DibSurface::create(width, height)?;
    // SAFETY: both surfaces are this call's; a scaling copy between their device contexts.
    unsafe {
        // GDI HALFTONE filtering: a display-sized picture is scaled to a few hundred pixels and read at
        // a glance; the brush origin must travel with the mode (HALFTONE measures destination from it).
        let _ = SetStretchBltMode(target.dc, HALFTONE);
        let _ = SetBrushOrgEx(target.dc, 0, 0, None);
        if !StretchBlt(
            target.dc,
            0,
            0,
            width as i32,
            height as i32,
            source.dc,
            0,
            0,
            picture.width as i32,
            picture.height as i32,
            SRCCOPY,
        )
        .as_bool()
        {
            return None;
        }

        // GDI writes colour without alpha and the Shell composites premultiplied: a hover peek must
        // be opaque everywhere. Capture sources may leave alpha unset (`capture_window_pixels`).
        let rows =
            std::slice::from_raw_parts_mut(target.bits(), width as usize * height as usize * 4);
        for pixel in rows.as_chunks_mut::<4>().0 {
            pixel[3] = 255;
        }
    }

    Some(target)
}

/// Screen-space `RECT` of `hwnd`'s client area, or `None` when it has no area (`GetClientRect` fails or
/// a side <= 0, as a minimized window). The client area, not the window rect, is what a mirror draws
/// (`fSourceClientAreaOnly`, `settle_mirror`); no area keeps the stored picture (`sync_pin_mirror`).
/// XREF: `still_probe::start` uses this to sample the pin host's box on the desk.
pub(super) unsafe fn client_area_on_the_screen(hwnd: HWND) -> Option<RECT> {
    let mut area = RECT::default();
    GetClientRect(hwnd, &mut area).ok()?;
    let (width, height) = (area.right - area.left, area.bottom - area.top);
    if width <= 0 || height <= 0 {
        return None;
    }

    let mut origin = POINT {
        x: area.left,
        y: area.top,
    };
    if !ClientToScreen(hwnd, &mut origin).as_bool() {
        return None;
    }

    Some(RECT {
        left: origin.x,
        top: origin.y,
        right: origin.x + width,
        bottom: origin.y + height,
    })
}

/// Aspect-preserving destination rect for `source_size` inside `client_area`, centred when aspects
/// differ; `None` when either side <= 0. UNIT: pixels in `client_area` coords. WHY: DWM stretches the
/// source into the destination, so an off-aspect or off-centre rect distorts the hover.
fn mirror_destination_rect(client_area: RECT, source_size: (i32, i32)) -> Option<RECT> {
    let avail_w = client_area.right - client_area.left;
    let avail_h = client_area.bottom - client_area.top;
    let (src_w, src_h) = source_size;
    if avail_w <= 0 || avail_h <= 0 || src_w <= 0 || src_h <= 0 {
        return None;
    }

    let scale = (avail_w as f64 / src_w as f64).min(avail_h as f64 / src_h as f64);
    let dst_w = ((src_w as f64 * scale).round() as i32).clamp(1, avail_w);
    let dst_h = ((src_h as f64 * scale).round() as i32).clamp(1, avail_h);
    let left = client_area.left + (avail_w - dst_w) / 2;
    let top = client_area.top + (avail_h - dst_h) / 2;
    Some(RECT {
        left,
        top,
        right: left + dst_w,
        bottom: top + dst_h,
    })
}

/// Register `source` as the stand-in's DWM thumbnail, replacing any prior registration.
/// ORDER: drop old registration and reset -> `fit_mirror_window` (destination is measured in the
/// resized client area) -> `mirror_destination_rect` -> `DwmRegisterThumbnail` ->
/// `DwmUpdateThumbnailProperties` (dest, visible, opacity 255, source client area only).
/// CONTRACT: `DwmRegisterThumbnail` failure stores `PinMirror { source: 0, source_process: 0, client,
/// thumbnail: 0 }`; update failure unregisters the new thumbnail and leaves `PinMirror::NOTHING`. Both
/// leave `already_shows` false, so the next `sync_pin_mirror` retries. SAFETY: `hwnd` is this app's
/// stand-in, `source` a window this app shows the pin in, `mirror` is `PIN_MIRROR`'s guarded state.
unsafe fn settle_mirror(
    hwnd: HWND,
    mirror: &mut PinMirror,
    source: HWND,
    source_process: u32,
    client: (i32, i32),
) {
    if mirror.thumbnail != 0 {
        let _ = DwmUnregisterThumbnail(mirror.thumbnail);
    }
    *mirror = PinMirror::NOTHING;

    // ORDER: resize the stand-in before measuring; the destination lives in the new client area.
    fit_mirror_window(hwnd, client);

    let mut area = RECT::default();
    if GetClientRect(hwnd, &mut area).is_err() {
        return;
    }
    let Some(destination) = mirror_destination_rect(area, client) else {
        return;
    };

    let Ok(thumbnail) = DwmRegisterThumbnail(hwnd, source) else {
        *mirror = PinMirror {
            source: 0,
            source_process: 0,
            client,
            thumbnail: 0,
        };
        return;
    };

    let properties = DWM_THUMBNAIL_PROPERTIES {
        dwFlags: DWM_TNP_RECTDESTINATION | DWM_TNP_SOURCECLIENTAREAONLY | DWM_TNP_VISIBLE,
        rcDestination: destination,
        rcSource: RECT::default(),
        opacity: 255,
        fVisible: true.into(),
        // A player's window is a frame around its picture; the picture is its client area, so mirror
        // the client area and not the window chrome.
        fSourceClientAreaOnly: true.into(),
    };

    if DwmUpdateThumbnailProperties(thumbnail, &properties).is_err() {
        let _ = DwmUnregisterThumbnail(thumbnail);
        return;
    }

    *mirror = PinMirror {
        source: source.0 as isize,
        source_process,
        client,
        thumbnail,
    };
}

/// Move the stand-in off every display (`pin_taskbar::TASKBAR_OFFSCREEN`) so its *client area* is
/// `client` pixels. GOTCHA: a thumbnail destination is measured in the client area, not the window
/// rect; the frame is measured live (`GetWindowRect - GetClientRect`, clamped >= 0) rather than derived
/// from `pin_taskbar::stand_in_style`, leaving the client the source's exact shape.
unsafe fn fit_mirror_window(hwnd: HWND, client: (i32, i32)) {
    let mut window = RECT::default();
    let mut area = RECT::default();
    let _ = GetWindowRect(hwnd, &mut window);
    let _ = GetClientRect(hwnd, &mut area);

    // Measured frame around the client area; a gone window reports nothing, leaving frame (0, 0).
    let frame = (
        (window.right - window.left - (area.right - area.left)).max(0),
        (window.bottom - window.top - (area.bottom - area.top)).max(0),
    );

    let _ = MoveWindow(
        hwnd,
        pin_taskbar::TASKBAR_OFFSCREEN,
        pin_taskbar::TASKBAR_OFFSCREEN,
        client.0 + frame.0,
        client.1 + frame.1,
        false,
    );
}

/// The window the pin's picture is in, or `None` when none is on screen to mirror.
/// ORDER: refuses every source while a bubble shows (`pin_is_collapsed` &&
/// `pin_bubble::showing_bubble_window().is_some()`: a bubble is square/menu-tall and would overwrite the
/// pin's aspect and still). If the kind draws in a window of its own (`draws_in_a_window_of_its_own`,
/// path from `pinned_media_owner`), asks only that one: `webview_preview::showing_hwnd` for engine
/// kinds, `VIDEO_HWND` otherwise. Else the first visible of
/// `[VIDEO_HWND, webview_preview::showing_hwnd, PREVIEW_HWND]`. `None` when none passes `on_the_screen`;
/// callers keep their existing mirror on `None`.
pub(super) fn mirror_source(kind: Option<MediaType>) -> Option<HWND> {
    if pin_is_collapsed() && pin_bubble::showing_bubble_window().is_some() {
        return None;
    }

    let player = VIDEO_HWND.load(Ordering::SeqCst);
    let document = webview_preview::showing_hwnd();
    let preview = PREVIEW_HWND.load(Ordering::SeqCst);

    if let Some(kind) = kind.filter(|kind| {
        pinned_media_owner().is_some_and(|(path, _)| kind.draws_in_a_window_of_its_own(&path))
    }) {
        let own = if kind.is_engine() { document } else { player };
        return on_the_screen(HWND(own as *mut _));
    }

    [player, document, preview]
        .into_iter()
        .find_map(|window| on_the_screen(HWND(window as *mut _)))
}

/// `Some(hwnd)` iff it is a real visible window (`IsWindow && IsWindowVisible`); a stale handle (a
/// player that ended, a number this app has not cleared yet) and a hidden window both compose
/// nothing, so both answer `None` rather than a handle to mirror.
fn on_the_screen(hwnd: HWND) -> Option<HWND> {
    if hwnd.is_invalid() {
        return None;
    }

    // SAFETY: this app's own handle (window, player or engine); both calls only query it.
    unsafe { (IsWindow(hwnd).as_bool() && IsWindowVisible(hwnd).as_bool()).then_some(hwnd) }
}

/// Stand-in client size for a source client of `client`: same aspect, longest side capped at
/// `PIN_MIRROR_MAX_PIXELS` (rounded to nearest, sides >= 1). UNIT: pixels. WHY exact aspect: the Shell
/// stretches the source into the box given, so another shape draws another shape.
fn mirror_size(client: (i32, i32)) -> (i32, i32) {
    let (width, height) = client;
    let (width, height) = (width.max(1), height.max(1));
    let longest = width.max(height);
    if longest <= PIN_MIRROR_MAX_PIXELS {
        return (width, height);
    }

    let share = PIN_MIRROR_MAX_PIXELS as f32 / longest as f32;
    (
        ((width as f32 * share).round() as i32).max(1),
        ((height as f32 * share).round() as i32).max(1),
    )
}

/// Client size `(width, height)` of `hwnd` via `GetClientRect`, or `None` when the call fails (a gone
/// window). UNIT: pixels. CONTRACT: zero/negative sides returned as-is; callers filter
/// (`client_area_on_the_screen`) or clamp (`mirror_size`).
unsafe fn client_size(hwnd: HWND) -> Option<(i32, i32)> {
    let mut client = RECT::default();
    GetClientRect(hwnd, &mut client).ok()?;
    Some((client.right - client.left, client.bottom - client.top))
}

/// Owning process id of `hwnd` (`GetWindowThreadProcessId`, 0 on failure); half a mirror's identity.
/// WHY: HWNDs are reused — a player ended and relaunched in one tick (walk step, seek, relaunch) can
/// get the same handle and box, leaving a mirror on a dead window with nothing drawn (`already_shows`).
unsafe fn window_process(hwnd: HWND) -> u32 {
    let mut process: u32 = 0;
    // SAFETY: the handle passed `IsWindow` in `on_the_screen`; this only reads its process id.
    let _ = GetWindowThreadProcessId(hwnd, Some(&mut process));
    process
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A pin the size of a display is brought down to the ceiling with its shape kept: what the Shell
    /// draws is stretched into the box it is given, so a box of another shape is another picture.
    #[test]
    fn a_mirror_is_the_shape_of_what_it_shows_and_never_larger_than_the_ceiling() {
        assert_eq!(
            mirror_size((320, 200)),
            (320, 200),
            "a pin smaller than the ceiling is mirrored at its own size"
        );
        assert_eq!(
            mirror_size((PIN_MIRROR_MAX_PIXELS, 100)),
            (PIN_MIRROR_MAX_PIXELS, 100),
            "and one exactly at it is not touched"
        );

        let (width, height) = mirror_size((3840, 2160));
        assert_eq!(width, PIN_MIRROR_MAX_PIXELS, "a larger one is brought down");
        assert_eq!(height, 360, "and keeps the shape it was brought down from");

        let (width, height) = mirror_size((2160, 3840));
        assert_eq!(height, PIN_MIRROR_MAX_PIXELS);
        assert_eq!(width, 360, "in either direction, since a pin may be tall");

        // A source with no size at all — a window that has been created and not yet laid out — is
        // still a box, because a thumbnail drawn into a box of no width is a division nobody wants.
        assert_eq!(mirror_size((0, 0)), (1, 1));
    }

    /// The comparison the tick makes: a mirror asked for twice is asked for once.
    #[test]
    fn a_mirror_is_only_settled_again_when_what_it_shows_or_the_box_it_is_in_changes() {
        let holding = PinMirror {
            source: 0x1000,
            source_process: 40,
            client: (400, 300),
            thumbnail: 7,
        };

        assert!(holding.already_shows(0x1000, 40, (400, 300)));
        assert!(
            !holding.already_shows(0x2000, 40, (400, 300)),
            "another pin is another picture"
        );
        assert!(
            !holding.already_shows(0x1000, 41, (400, 300)),
            "and a window made again in the number of the one before it is another window: the \
             registration this stands for is one the Shell draws nothing into, so the picture has \
             to be taken again"
        );
        assert!(
            !holding.already_shows(0x1000, 40, (401, 300)),
            "and the same pin in another box is another picture too"
        );
        assert!(
            !PinMirror::NOTHING.already_shows(0x1000, 40, (400, 300)),
            "a stand-in showing nothing is never already showing the pin"
        );
    }

    #[test]
    fn thumbnail_size_preserves_exact_aspect_ratio_and_clamps() {
        assert_eq!(thumbnail_size((0, 100), (320, 180)), None);
        assert_eq!(thumbnail_size((100, -1), (320, 180)), None);
        // Smaller than requested -> kept at own size.
        assert_eq!(thumbnail_size((200, 150), (80, 60)), Some((80, 60)));
        // Landscape 16:9 into 200x150 -> 200x113 (rounded, not truncated to 112).
        assert_eq!(thumbnail_size((200, 150), (1920, 1080)), Some((200, 113)));
        // Portrait 9:16 into 200x150 -> 84x150.
        assert_eq!(thumbnail_size((200, 150), (1080, 1920)), Some((84, 150)));
        // Square into landscape request -> 150x150.
        assert_eq!(thumbnail_size((200, 150), (1000, 1000)), Some((150, 150)));
        // Extreme aspect clamped to [1..=max].
        assert_eq!(thumbnail_size((100, 100), (4000, 10)), Some((100, 1)));
        assert_eq!(thumbnail_size((100, 100), (10, 4000)), Some((1, 100)));
    }

    #[test]
    fn mirror_destination_rect_preserves_aspect_without_stretching() {
        let empty = RECT {
            left: 0,
            top: 0,
            right: 0,
            bottom: 100,
        };
        assert_eq!(mirror_destination_rect(empty, (320, 180)), None);
        assert_eq!(
            mirror_destination_rect(
                RECT {
                    left: 0,
                    top: 0,
                    right: 200,
                    bottom: 200,
                },
                (0, 180)
            ),
            None
        );

        // Matching 16:9 rect -> fills exactly.
        let exact = RECT {
            left: 0,
            top: 0,
            right: 320,
            bottom: 180,
        };
        assert_eq!(mirror_destination_rect(exact, (320, 180)), Some(exact));

        // 16:9 source in a 200x200 square client -> centered 200x113, never stretched to 200x200.
        let square = RECT {
            left: 0,
            top: 0,
            right: 200,
            bottom: 200,
        };
        let dst = mirror_destination_rect(square, (1920, 1080)).unwrap();
        assert_eq!((dst.right - dst.left, dst.bottom - dst.top), (200, 113));
        assert_eq!(dst.top, 43);

        // 9:16 portrait source in a 200x200 square client -> centered 113x200.
        let dst_p = mirror_destination_rect(square, (1080, 1920)).unwrap();
        assert_eq!(
            (dst_p.right - dst_p.left, dst_p.bottom - dst_p.top),
            (113, 200)
        );
        assert_eq!(dst_p.left, 43);
    }

    #[test]
    fn pixels_are_non_black_rejects_blank_frames() {
        assert!(!pixels_are_non_black(&[0, 0, 0, 255, 0, 0, 0, 0]));
        assert!(pixels_are_non_black(&[0, 0, 0, 255, 1, 0, 0, 255]));
    }

    #[test]
    fn a_pin_picture_inside_the_shells_box_is_kept_and_a_larger_one_is_fitted_down() {
        let small: Vec<u8> = [10u8, 20, 30, 255]
            .into_iter()
            .cycle()
            .take(320 * 180 * 4)
            .collect();
        let kept = pin_picture_within_the_shells_box(small.clone(), 320, 180)
            .expect("a picture inside the box is kept");
        assert_eq!((kept.width, kept.height), (320, 180));
        assert_eq!(kept.pixels, small, "and is kept pixel for pixel");

        let large = vec![9u8; 2560 * 1440 * 4];
        let fitted = pin_picture_within_the_shells_box(large, 2560, 1440)
            .expect("a picture past the box is fitted into it");
        assert_eq!((fitted.width, fitted.height), (1920, 1080));
        assert_eq!(
            fitted.pixels.len(),
            1920 * 1080 * 4,
            "the stored buffer is the fitted picture, not the 4K frame it came from"
        );

        let portrait = pin_picture_within_the_shells_box(vec![0u8; 1080 * 1920 * 4], 1080, 1920)
            .expect("a portrait picture is fitted too");
        assert_eq!((portrait.width, portrait.height), (608, 1080));

        assert!(pin_picture_within_the_shells_box(Vec::new(), 0, 10).is_none());
        assert!(pin_picture_within_the_shells_box(vec![0u8; 8], 10, 10).is_none());
    }
}
