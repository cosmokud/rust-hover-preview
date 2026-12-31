//! What a pin is: `PinnedPreview` state, focus/keyboard claim, band geometry, backdrops, the
//! transport model, tooltip, and the Shell association lookup.

use super::*;

/// Whether a pin is up and collapsed into its bubble; false with no pin or a poisoned lock.
///
/// Read from `PinState::Up(pin).collapsed` under `pin_state()` (blocking lock), never a side flag:
/// a separate atomic could disagree with the pin and outlive it.
/// When true no other window belongs on top of the bubble: callers hide/skip players and engine
/// windows (e.g. `src/ui/preview_window/ffplay_window.rs` hides the player).
pub(super) fn pin_is_collapsed() -> bool {
    pin_state().is_some_and(|state| state.pin().is_some_and(|pin| pin.collapsed))
}

/// Whether the pin holds the keyboard: `GetFocus() == pinned_window()`; false with no pin.
///
/// Asked of Windows live on each call, never cached: a `SetFocus` refused by the foreground lock
/// would leave a cached flag stale-true and later presses would stop re-asking (pin deaf to
/// keys).
pub(crate) fn pin_is_focused() -> bool {
    if !pinned() {
        return false;
    }

    // SAFETY: `GetFocus` (this thread's focus window) and `pinned_window` (reads `PREVIEW_HWND` /
    // `REAL_PIN_HWND`) are FFI calls with no dereference and no error case.
    // Compare against `pinned_window()`, not `PREVIEW_HWND`: own-window pins (pictures) hold the
    // keyboard in `src/ui/preview_window/pin_real_window.rs`.
    unsafe { GetFocus() == pinned_window() }
}

/// Take foreground and keyboard for the pin on a press, drag or keyboard reclaim:
/// `src/ui/preview_window/pin_input.rs::press_the_pin`,
/// `src/ui/preview_window/pin_drag.rs::settle_pinned_engine_press`,
/// `src/ui/preview_window/pin_bubble.rs::restore_pin`, `src/ui/preview_window/pin_info_panel.rs`
/// panel press, `src/ui/preview_window/pin_chrome_layout.rs::pin_ask_keyboard_back`,
/// `src/ui/preview_window/pin_lifecycle.rs` tray restore.
///
/// CONTRACT: the keyboard claim is written only on Windows' answer (`pin_is_focused()`), never on
/// the ask: the foreground lock refuses `SetForegroundWindow`/`SetFocus` routinely (ordinary, not a
/// fault), and a claim written on the ask would hold a keyboard never granted and a stale `behind`.
/// A refused press leaves no claim so the next press retries; Windows drops an earned claim on
/// deactivation (`WM_ACTIVATE` -> `pin_release_focus`).
/// Never called on take-up: a pin appears where the pointer is and must not steal focus from a
/// rename box. ORDER: `set_focusable(true)` -> remember `GetForegroundWindow` ->
/// `note_the_app_moved_the_caret` -> `set_foreground` -> `set_focus` -> `take_keyboard`.
///
/// # Safety
/// `hwnd` must be a live pin/bubble window handle owned by the calling thread; `window` acts on it
/// (Win32 foreground/focus/style calls).
pub(super) unsafe fn pin_take_focus(hwnd: HWND, window: &dyn PinWindow) {
    if !pinned() {
        return;
    }

    // Recorded before the asks: the only moment the window in front is still the one the user was
    // in. Raw `GetForegroundWindow` only: resolving the ordinary window behind
    // (`src/ui/preview_window/pin_lifecycle.rs::the_window_behind`) walks the z-order and is deferred
    // to hand-back (`src/ui/preview_window/pin_window.rs::hand_keyboard_back`), keeping this press
    // path cheap. GOTCHA: the recorded window may be one of ours (e.g. a player started by a step);
    // `the_window_behind` rejects own windows and resolves the listing at hand-back.
    // SAFETY: `GetForegroundWindow` is an FFI read of a handle, no dereference.
    let behind = GetForegroundWindow().0 as isize;

    // ORDER: clear `WS_EX_NOACTIVATE` before asking for focus (`SetFocus` on a non-activatable
    // window is refused; `pin_set_focusable`).
    window.set_focusable(hwnd.0 as isize, true);

    // ORDER: note before the ask. The `SetForegroundWindow` activation must be attributed to this
    // app's own caret move, not to a press on the pair's taskbar button
    // (`src/ui/preview_window/pin_film_host.rs::note_the_app_moved_the_caret`).
    pin_film_host::note_the_app_moved_the_caret();

    window.set_foreground(hwnd.0 as isize);
    window.set_focus(hwnd.0 as isize);

    // CONTRACT: write the keyboard claim only on `pin_is_focused()`. A refused press leaves no
    // claim (next press retries); a claim an earlier press earned is kept until Windows drops it on
    // deactivation (`WM_ACTIVATE`).
    take_keyboard(behind, pin_is_focused());
}

/// Give the pin the caret without taking the foreground: called from
/// `src/ui/preview_window/pin_film_host.rs::answer_an_activation_of_the_host` on film-host activation.
///
/// WHY no foreground: the Shell owns the taskbar button on the film host under either `Always On
/// Top` setting (`src/ui/preview_window/pin_film_host.rs::the_button_follows_the_setting`,
/// `answer_an_activation_of_the_host`; it activates/minimizes the host on click); making the pin
/// foreground would take that away (`src/ui/preview_window/pin_film_host.rs::the_shell_put_the_host_down`).
/// Caret is enough:
/// `GetFocus() == pin` routes keys to the pin's `WM_KEYDOWN`; the low-level key hook sees the host
/// as foreground, gets no pin from `key_input::the_pin_of_the_window`, and passes the key on.
/// CONTRACT: `behind` recorded as `GetForegroundWindow()` is this app's own host;
/// `src/ui/preview_window/pin_lifecycle.rs::the_window_behind` refuses own windows on hand-back.
/// ORDER: `set_focusable(true)` -> `note_the_app_moved_the_caret` -> `set_focus` -> `take_keyboard`.
///
/// # Safety
/// `hwnd` must be a live pin/preview window handle for `window.set_focusable`/`set_focus`.
pub(super) unsafe fn pin_take_the_caret(hwnd: HWND, window: &dyn PinWindow) {
    if !pinned() {
        return;
    }

    window.set_focusable(hwnd.0 as isize, true);

    // ORDER: note before the ask, like `pin_take_focus`: this activation is the app's own caret move,
    // not the second click on the pair's taskbar button
    // (`src/ui/preview_window/pin_film_host.rs::note_the_app_moved_the_caret`).
    pin_film_host::note_the_app_moved_the_caret();

    window.set_focus(hwnd.0 as isize);

    take_keyboard(GetForegroundWindow().0 as isize, pin_is_focused());
}

/// Drop the pin's keyboard claim on `WM_ACTIVATE` `WA_INACTIVE`
/// (`src/ui/preview_window/window_proc.rs`): the user is in another window.
///
/// CONTRACT: does nothing to the window now in front (it already has focus; re-asking could raise a
/// window over the user); clears `PinUp::keyboard` via
/// `src/ui/preview_window/pin_window.rs::release_keyboard`, dropping `behind` with it so no stale
/// hand-back target survives.
pub(super) fn pin_release_focus() {
    release_keyboard();
}

/// Set or clear `WS_EX_NOACTIVATE` on a pin window (`focusable`), then ask the window to re-read
/// its style via `SetWindowPos(SWP_FRAMECHANGED)`.
///
/// Hover preview and bubble start non-activatable (`WS_EX_NOACTIVATE`) so a hover under a rename
/// box cannot steal focus; a pressed pin must be activatable. CONTRACT: the real pin window
/// (`src/ui/preview_window/pin_real_window.rs::real_pin_window`) is created activatable and kept
/// between pins (`hide_real_pin_window`), so `focusable == false` on it returns early: stamping it
/// would make every later click fail to activate. `GetWindowLongPtrW == 0` is a read failure (not an
/// empty style; a live window carries at least `WS_EX_LAYERED`) -> bail rather than wipe style
/// bits. `SetWindowLongPtrW == 0` is a write failure -> bail, window keeps its old style.
///
/// # Safety
/// `hwnd` must be a live window handle of this app's (Win32 ex-style read/write + SetWindowPos).
pub(super) unsafe fn pin_set_focusable(hwnd: HWND, focusable: bool) {
    if !focusable && pin_real_window::real_pin_window().is_some_and(|pin| pin == hwnd) {
        return;
    }

    let style = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
    if style == 0 {
        // 0 = GetWindowLongPtrW failed (invalid/dead hwnd), not an empty style: writing `wanted`
        // computed from 0 would clear `WS_EX_LAYERED`/`WS_EX_TOOLWINDOW`/`WS_EX_TOPMOST` and turn
        // the preview into a window that draws nothing.
        return;
    }

    let wanted = if focusable {
        style & !(WS_EX_NOACTIVATE.0 as isize)
    } else {
        style | WS_EX_NOACTIVATE.0 as isize
    };

    if wanted == style {
        return;
    }

    // SetWindowLongPtrW returns the previous style, 0 on failure; on 0 the window keeps its old
    // style (still non-activatable).
    if SetWindowLongPtrW(hwnd, GWL_EXSTYLE, wanted) == 0 {
        return;
    }

    // GOTCHA: ex-style is cached; without SWP_FRAMECHANGED the window keeps refusing focus from
    // its creation-time style.
    let _ = SetWindowPos(
        hwnd,
        None,
        0,
        0,
        0,
        0,
        SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
    );
}

/// Caption band height in physical px at `dpi`: 0 for `MediaType::Audio`, else
/// `logical_px(dpi, PIN_CAPTION_PIXELS).max(1)` (30 logical px).
/// Stored in `PinnedPreview::caption`; recomputed on DPI/display change
/// (`src/ui/preview_window/pin_geometry.rs::replace_pinned_window`,
/// `carry_pinned_window_to_the_display_beside_with`). WHY 0 for a sound: its card carries its own
/// title and controls, a caption would be a second title bar over the card.
pub(super) fn pinned_caption_height(dpi: u32, kind: Option<MediaType>) -> i32 {
    match kind {
        Some(MediaType::Audio) => 0,
        _ => logical_px(dpi, PIN_CAPTION_PIXELS).max(1),
    }
}

/// Transport-bar band height in physical px at `dpi`: `logical_px(dpi, PIN_TRANSPORT_PIXELS).max(1)`
/// (30 logical px) when `transport`, else 0.
pub(super) fn pinned_transport_height(dpi: u32, transport: bool) -> i32 {
    if transport {
        logical_px(dpi, PIN_TRANSPORT_PIXELS).max(1)
    } else {
        0
    }
}

/// Room a pinned window leaves for its media: `bounds` (display work area, screen px) inset by
/// `caption` at the top and `pinned_transport_height(dpi, transport)` at the bottom; `bounds`
/// unchanged when `overlay` (chrome drawn over media,
/// `src/ui/preview_window/pin_chrome_layout.rs::pin_overlay_chrome`).
/// Playlist band rows are not subtracted here (`PinnedPreview::window_box` adds them).
pub(super) fn pinned_room(
    bounds: ScreenBounds,
    dpi: u32,
    transport: bool,
    overlay: bool,
    caption: i32,
) -> ScreenBounds {
    if overlay {
        return bounds;
    }

    ScreenBounds {
        left: bounds.left,
        top: bounds.top + caption,
        right: bounds.right,
        bottom: bounds.bottom - pinned_transport_height(dpi, transport),
    }
}

/// Window box derived from media box `content`: `content` extended by `caption` above and
/// `pinned_transport_height(dpi, transport)` below; `content` unchanged when `overlay`.
/// Excludes the sound-card playlist band (`PinnedPreview::window_box` adds `playlist_rows`).
pub(super) fn pinned_window_box_of(
    content: ScreenRegion,
    dpi: u32,
    transport: bool,
    overlay: bool,
    caption: i32,
) -> ScreenRegion {
    if overlay {
        return content;
    }

    (
        content.0,
        content.1 - caption,
        content.2,
        content.3 + pinned_transport_height(dpi, transport),
    )
}

/// Media band of a window: `(top_row, height)` in window client px.
/// CONTRACT: `overlay` -> `(0, height.max(1))` (media is the whole window); else `top = caption`,
/// `height = (height - caption - transport - playlist.max(0)).max(1)`. `playlist` is the sound
/// card's playlist band rows (`src/ui/preview_window/pin_playlist.rs::playlist_rows`) and must come
/// off the media band so a card is not stretched into rows the band took.
pub(super) fn pinned_band_rows(
    height: i32,
    caption: i32,
    transport: i32,
    overlay: bool,
    playlist: i32,
) -> (i32, i32) {
    if overlay {
        (0, height.max(1))
    } else {
        (
            caption,
            (height - caption - transport - playlist.max(0)).max(1),
        )
    }
}

/// `pinned_band_rows` for one pin: reads `window_size().1`, `caption`,
/// `pinned_transport_height(dpi, transport_bar)`, `overlay` and `pin_playlist::playlist_rows(pin)`.
/// Callers: sound-card geometry/press (`src/ui/preview_window/pin_lifecycle.rs::{pin_audio_control_at,
/// pin_audio_facts_at, pin_audio_command_bar_band}`,
/// `src/ui/preview_window/pin_input.rs::pinned_audio_volume_button`),
/// find bar (`src/ui/preview_window/text_find.rs::find_bar_over`), tests. Paint reads
/// `pinned_band_rows` directly from `PinnedPaint` fields.
pub(super) fn pinned_media_band_rows(pin: &PinnedPreview) -> (i32, i32) {
    pinned_band_rows(
        pin.window_size().1,
        pin.caption,
        pinned_transport_height(pin.dpi, pin.transport_bar),
        pin.overlay,
        pin_playlist::playlist_rows(pin),
    )
}

/// Largest box of `orig_dims`' aspect (dims clamped >= 1) fitting `room` at `scale`
/// (`src/ui/preview_window/pixels.rs::scale_dimensions`).
/// CONTRACT: `FitToScreen` scales up and down to the room (maximize fills the room); `Percent(n)` is
/// `n%` of `orig_dims` capped at fit, so `Percent(100)` = own pixels fitted into the new room
/// (unmaximized display carry: `src/ui/preview_window/pin_geometry.rs::pin_replaced_box`). Window
/// is fitted to the media, so no letterbox box of a fixed shape is left around it.
pub(super) fn pinned_media_box(
    orig_dims: (u32, u32),
    room: ScreenBounds,
    scale: PreviewScale,
) -> (i32, i32) {
    let (room_width, room_height) = room.room();
    let (width, height) = scale_dimensions(
        orig_dims.0.max(1),
        orig_dims.1.max(1),
        room_width,
        room_height,
        scale,
    );

    (width as i32, height as i32)
}

/// Backdrop a media kind composites over: `Loading` -> `Transparent`; `Dds` -> `Backdrop::Dds`,
/// `Design` -> `Backdrop::Design`, `Vector` -> `Backdrop::Vector`, everything else ->
/// `Backdrop::Image`; value resolved by `src/ui/preview_window/engine_render.rs::current_background`
/// (`src/formats/routing.rs::backdrop_value`, tray `Background`).
/// GOTCHA: this match is not exhaustive over `MediaType` on purpose (`_ => Image`); engine pages'
/// (`EngineSvg`/`EngineFont`) Vector/Font/Html backdrops come from
/// `src/formats/routing.rs::backdrop_of` (`src/ui/preview_window/engine_render.rs::engine_background`),
/// not here.
pub(super) fn preview_background(kind: MediaType) -> TransparentBackground {
    if kind.is_loading() {
        TransparentBackground::Transparent
    } else {
        current_background(match kind {
            MediaType::Dds => crate::formats::routing::Backdrop::Dds,
            MediaType::Design => crate::formats::routing::Backdrop::Design,
            MediaType::Vector => crate::formats::routing::Backdrop::Vector,
            _ => crate::formats::routing::Backdrop::Image,
        })
    }
}

/// `CONFIG.zoom_background` (or `DEFAULT_ZOOM_BACKGROUND` on poisoned lock): backdrop filling the
/// band beside a zoomed, opaque pinned picture.
/// Config key `zoom_background` (tray `Image → Pin Mode → Zoom Background`: Black default, White,
/// Checkerboard; `sanitize_zoom_background` clamps, no `Transparent`). Never read for hover
/// pictures or unzoomed pins, nor for pictures with any transparent pixel
/// (`pinned_band_backdrop`).
pub(super) fn zoom_background() -> TransparentBackground {
    CONFIG
        .lock()
        .map(|cfg| cfg.zoom_background)
        .unwrap_or(DEFAULT_ZOOM_BACKGROUND)
}

/// Backdrop for the band a zoomed pinned picture reveals: `zoom_background()` when `zoomed &&
/// opaque`, else `preview_background(kind)`.
/// CONTRACT: any transparent pixel (`opaque == false`) keeps the kind/Background backdrop (including
/// `Transparent`) at every zoom; an opaque zoomed picture uses `Zoom Background`. Pure fn so the
/// rule is testable without a window; callers in
/// `src/ui/preview_window/paint.rs::render_pinned_preview_at` pass `media.current_frame_is_opaque()`.
pub(super) fn pinned_band_backdrop(
    kind: MediaType,
    zoomed: bool,
    opaque: bool,
) -> TransparentBackground {
    if zoomed && opaque {
        zoom_background()
    } else {
        preview_background(kind)
    }
}

/// The pinned preview: state of the standing pin, held in `PinState::Up` under `PIN_STATE`.
///
/// Rebuilt by `src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts` on every
/// take-up and swap install; pinning is not a reload (the same media frame is kept, chrome is
/// added around `content`). Read by window procedures, repaints and the preview loop.
/// `pinned()` (`src/ui/preview_window/requests.rs` -> `PIN_UP_HERE`) answers lock-free whether a pin
/// is up; the fields here need `pin_state()` (`src/ui/preview_window/pin_window.rs`).
pub(super) struct PinnedPreview {
    /// File on screen; relayout, presses and steps answer from this, not the take-up file.
    pub(super) path: PathBuf,
    /// Resolved `HoverFacts` for geometry/scale, inherited from the hover or read at take-up
    /// (`src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts`).
    /// `src/ui/preview_window/pin_geometry.rs::pin_box_inputs` reuses it only when
    /// `facts.probe.path() == path`, else re-reads.
    pub(super) hover_facts: Option<Arc<HoverFacts>>,
    /// Caption facts after the file name, captured at take-up/swap (`PinInfo`); formatted on every
    /// paint via `current_pin_info_mode()` (`Information → Verbosity → Pin Mode`).
    pub(super) info: PinInfo,
    /// Media box on screen (screen px); the window adds caption/transport/playlist around it
    /// (`PinnedPreview::window_box`, in `src/ui/preview_window/pin_lifecycle.rs`).
    pub(super) content: ScreenRegion,
    /// Longest-side ceiling (px) for media fitted into this pin, `None` until a bound is known.
    /// Set from the box on: first shaped take-up (`src/ui/preview_window/pin_swap.rs::pin_bound_after`),
    /// resize drag (`src/ui/preview_window/pin_geometry.rs::apply_pin_drag`), maximize/reset
    /// (`toggle_pin_maximized`, `reset_pinned_size`), zoom that changes the window
    /// (`src/ui/preview_window/pin_zoom.rs::step_pin_zoom`), display carry; move leaves it.
    /// WHY one side, not the previous box: a swap fits the next file's shape into the square of
    /// this side rather than into the last swap's box, so walking through files of different shapes
    /// cannot shrink the pin step by step (`src/ui/preview_window/pin_swap.rs::pin_update_plan`).
    pub(super) bound: Option<i32>,
    /// Wheel zoom view (drawn size/pan/centre) for zoomable pictures (`MediaType::is_zoomable_picture`),
    /// else `None`. Reset to `PinZoom::filling(content)` by any whole-window box change
    /// (`src/ui/preview_window/pin_zoom.rs::reset_pin_zoom`).
    /// `src/ui/preview_window/pin_zoom.rs::pin_zoom_view` additionally filters `!collapsed` and
    /// `dragging.is_none()`.
    pub(super) zoom: Option<PinZoom>,
    /// Pre-maximize media box while maximized, else `None` (`pin_maximize_decided` stores
    /// `Some(content)`). Restore fits current shape into it (`pin_restored_box`). Dropped when a
    /// drag/move/centre/zoom changes the box (`pin_restore_box` keeps it only if
    /// `dragged_from == dragged_to`); translated on display/DPI change (`translate_restore_rect`).
    pub(super) restore: Option<ScreenRegion>,
    /// Display DPI the pin is on: scales logical measurements (`logical_px`) and card layout;
    /// updated on display/DPI change (`src/ui/preview_window/pin_geometry.rs::replace_pinned_window`,
    /// `carry_pinned_window_to_the_display_beside_with`, `src/ui/preview_window/pin_film_host.rs`).
    pub(super) dpi: u32,
    /// Full pixel height of the display the pin is on; page/archive/audio fonts scale as a share of
    /// this (`src/text/text_paint.rs::TextMetrics::for_screen_height`). Updated with `dpi`.
    pub(super) screen_height: u32,
    /// `PreviewScale` share the pinned sound card was laid out at (`MediaData::audio_scale` read at
    /// take-up; `Some` only for `MediaType::Audio`, else `None`). `pinned_audio_options` resolves
    /// card control geometry from this share, so an Audio Scaling config change reaches the next
    /// take-up only (hover keeps the share in `MediaData::audio_scale`).
    pub(super) audio_scale: Option<PreviewScale>,
    /// Kind carries a transport bar (`pin_transport_kind`), fixed at take-up; window height and
    /// `pinned_band_rows` read it.
    pub(super) transport_bar: bool,
    /// Bar controls drive a real player: `pin_transport_live(kind)` = `pin_transport_kind(kind) &&
    /// !is_played_picture(kind)` -> true for `Video` and `NativeVideo`, false for played pictures
    /// (app-owned hold, `transport_controllable`). Feeds `BarShape::interactive`
    /// (`src/ui/preview_window/pin_input.rs::PinnedTransportBar`).
    pub(super) transport_live: bool,
    /// Edge/caption resizing policy for the kind (`pin_frame`), fixed at take-up.
    pub(super) frame: PinFrame,
    /// Chrome drawn over the media rather than in bands around it (`pin_overlay_chrome`), fixed at
    /// take-up: `EngineSvg`/`EngineFont` -> `!page_runs`, other non-engine kinds ->
    /// `pin_frame == Shaped`, `None` -> false. Window box and media band derive from it.
    pub(super) overlay: bool,
    /// Pointer may ask this pin's chrome to show/hide; equals `overlay` (`pin_hides_chrome`).
    /// Starts `PinChrome::hidden()` for a `hides_chrome` kind (no timed arrival in production),
    /// `PinChrome::always()` for other kinds — only on a first pin or a chrome-mode change; a
    /// same-mode take-up carries the standing `PinChrome`
    /// (`src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts`). Test-only
    /// arrival window: `PinChrome::on_arrival`.
    pub(super) hides_chrome: bool,
    /// Caption band height in px (`pinned_caption_height`), 0 for `Audio`; recomputed on DPI change
    /// (`src/ui/preview_window/pin_geometry.rs::replace_pinned_window`). Every hit test/band reads
    /// this one number.
    pub(super) caption: i32,
    /// Current strip visibility (`caption`/`bar`) and test-only `until`; `hides_chrome` kinds show
    /// strips only while the pointer is near
    /// (`src/ui/preview_window/pin_chrome_layout.rs::refresh_pin_chrome`), band kinds always
    /// (`PinChrome`).
    pub(super) chrome: PinChrome,
    /// Window collapsed into its round bubble; gated on by `pin_is_collapsed` and every
    /// hidden-while-collapsed road.
    pub(super) collapsed: bool,
    /// Playback parked on collapse (`src/ui/preview_window/pin_bubble.rs::bubble_playback_to_park`),
    /// restored by `put_back_bubble_playback`; `None` when nothing was parked (gate off, nothing
    /// playing).
    pub(super) bubble_pause: Option<BubblePause>,
    /// Bubble press claimed playback for the hand: set by
    /// `src/ui/preview_window/pin_playback.rs::toggle_pinned_by_key` after giving back any park;
    /// `Pause on Minimize` switches stand down (`settle_bubble_playback` skips re-parking) until
    /// restore clears it (`src/ui/preview_window/pin_bubble.rs`).
    pub(super) bubble_run: bool,
    /// Caption button under pointer / left-pressed; painted from these, release acts on `pressed`.
    pub(super) hovered: Option<pin_chrome::CaptionButton>,
    pub(super) pressed: Option<pin_chrome::CaptionButton>,
    /// `(Instant, window point)` of the last press that reached
    /// `src/ui/preview_window/pin_input.rs::pinned_press_on`; read by
    /// `src/ui/preview_window/pin_input.rs::pin_double_click_press` (`within_double_click`:
    /// Windows double-click time and half `SM_CX/CYDOUBLECLK`).
    /// WHY manual: preview/bubble window classes have no `CS_DBLCLKS` (that style would swallow the
    /// second `WM_LBUTTONDOWN` of two presses on a caption button: Next/Prev must stay two
    /// commands). Reset to `None` on take-up, so a press either side of a swap is not a pair.
    pub(super) last_press: Option<(Instant, (i32, i32))>,
    /// Caption tooltip state (`PinTooltip`): hovered/shown button or text part and timers.
    pub(super) tooltip: PinTooltip,
    /// Active drag: window move, resize or picture pan (`PinDragAction`); blocks zoom
    /// (`src/ui/preview_window/pin_zoom.rs::pin_zoom_view`).
    pub(super) dragging: Option<PinDrag>,
    /// Playback clock state (`PinTransport`): duration, base, hold/pending hold, seek, bar part
    /// hover/press, subtitle track; drawn by the transport bar and read by seek/play/pause.
    pub(super) transport: PinTransport,
    /// Played picture (`is_played_picture`: GIF/APNG/animated WebP), fixed at take-up: frame-based
    /// seek (`pin_frame_share`) and FPS button.
    pub(super) transport_animated: bool,
    /// Start button is app-local frame hold/release (`is_played_picture`), not a player pause
    /// (`hold_the_picture_on_its_frame`).
    pub(super) transport_controllable: bool,
    /// Played-picture pace state (`PinFps`).
    pub(super) fps: PinFps,
    /// Per-window playback level and popup state
    /// (`PinVolume` in `src/ui/preview_window/pin_chrome_layout.rs`).
    pub(super) volume: PinVolume,
    /// Sound card control under pointer / left-pressed (`CardChrome` from `pinned_audio_chrome`);
    /// both `None` when no card/controls are shown.
    pub(super) audio_hovered: Option<CardControl>,
    pub(super) audio_pressed: Option<CardControl>,
    /// Sound card's four window buttons shown (cursor in their band and span); refreshed on moves
    /// and every tick (`src/ui/preview_window/pin_chrome_layout.rs::pin_audio_hover_refresh`).
    pub(super) audio_window_buttons: bool,
    /// Pointer on the card facts line (drives its marquee scroll via
    /// `src/ui/preview_window/pin_lifecycle.rs::audio_facts_line_engaged`); refreshed by
    /// `pin_audio_hover_refresh`.
    pub(super) audio_facts_hovered: bool,
    /// Facts-line row in card px `(left, top, right, bottom)` from
    /// `src/ui/preview_window/pin_lifecycle.rs::note_audio_facts_rect`; hit-tested by
    /// `pin_audio_facts_at` (y shifted by `pinned_media_band_rows`). `None` with no sound
    /// card/facts line.
    pub(super) audio_facts_rect: Option<(i32, i32, i32, i32)>,
    /// Right-click menu state (`PinMenu` in `src/ui/preview_window/pin_menu.rs`): panel open/page,
    /// flyout flags, hand-off.
    pub(super) menu: PinMenu,
}

#[cfg(test)]
impl PinnedPreview {
    /// Minimal picture pin for tests: `picture.png`, content `(0,0,100,100)`, `bound: Some(100)`,
    /// fill zoom, `dpi: 96`, `screen_height: TEXT_FONT_REFERENCE_HEIGHT`, `PinFrame::Shaped`,
    /// `overlay`/`hides_chrome` true, `PinChrome::always()`. Callers spread it with
    /// `..for_test()`; `src/ui/preview_window/tests.rs::overlay_pin` overrides content/chrome/bound.
    pub(crate) fn for_test() -> PinnedPreview {
        Self {
            path: PathBuf::from("picture.png"),
            hover_facts: None,
            info: PinInfo::default(),
            bound: Some(100),
            content: (0, 0, 100, 100),
            zoom: Some(PinZoom::filling((0, 0, 100, 100))),
            restore: None,
            dpi: 96,
            screen_height: crate::text::text_paint::TEXT_FONT_REFERENCE_HEIGHT,
            audio_scale: None,
            transport_bar: false,
            transport_live: false,
            frame: PinFrame::Shaped,
            overlay: true,
            hides_chrome: true,
            caption: pinned_caption_height(96, None),
            chrome: PinChrome::always(),
            collapsed: false,
            bubble_pause: None,
            bubble_run: false,
            hovered: None,
            pressed: None,
            last_press: None,
            tooltip: PinTooltip::default(),
            dragging: None,
            transport: PinTransport::default(),
            transport_animated: false,
            transport_controllable: false,
            fps: PinFps::default(),
            volume: PinVolume::default(),
            audio_hovered: None,
            audio_pressed: None,
            audio_window_buttons: false,
            audio_facts_hovered: false,
            audio_facts_rect: None,
            menu: PinMenu::default(),
        }
    }
}

/// Playback parked while the pin is collapsed into its bubble; restored by
/// `src/ui/preview_window/pin_bubble.rs::put_back_bubble_playback`.
///
/// Built by `pin_bubble.rs::bubble_playback_to_park` for a playing pin whose kind's
/// `Pause on Minimize` switch is on; restore matches on current media kind + park.
#[derive(Clone, Copy)]
pub(super) enum BubblePause {
    /// Media engine (`MediaType::NativeVideo`, or `Audio` on the engine route) paused in place;
    /// restored via `toggle_pinned_playback` / `video_player::set_paused(false)`.
    Engine,
    /// Player-owned playback, position in seconds. `Audio` (ffplay route): the player process
    /// was killed by `kill_player_process`; restore starts a new player at this second via
    /// `audio_engine.rs::start_audio_playback`. `Video`: parked by `toggle_pinned_playback`
    /// (mpv pipe / ffplay key hold, or `player_gone` fallback with no window); restore calls
    /// `toggle_pinned_playback` when `!pin_is_playing`.
    Player(f64),
}

/// Transport state of a pinned preview: video playback clock/hold/subtitle, and the file
/// `duration` used by the transport bar (including played pictures' frame-run length).
///
/// The media engine reports its own position and liveness; ffplay reports nothing and mpv only
/// reports `duration` (`mpv_ipc::duration`, stored by `settle_pin_duration`), so the fields below
/// record what this app asserted about them (see
/// `src/ui/preview_window/pin_playback.rs::pin_playhead` and `pin_is_playing`).
#[derive(Clone, Copy, Default)]
pub(super) struct PinTransport {
    pub(super) duration: Option<f64>,
    /// `(Instant::now(), second)` base of this app's playback clock (`transport_clock`):
    /// `begun` sets it when a player is up, `released` rebases it, `player_gone` clears it;
    /// `src/ui/preview_window/pin_playback.rs::seek_pinned_playback` (mpv in-place seek arm)
    /// also writes it directly.
    pub(super) started: Option<(Instant, f64)>,
    /// Hold position in seconds; `Some` while playback is held/paused or the player is gone
    /// (`player_gone`), `None` while playing. `pin_playhead` answers it first and
    /// `pin_is_playing`/`transport_playing` report not playing while it is set.
    /// Set by `begun(holding)`/`held`/`player_gone`, moved by `sought`, cleared by `released`
    /// and `begun(!holding)`.
    pub(super) paused_at: Option<f64>,
    /// Whether the hold in `paused_at` has not reached the player yet. Set only by
    /// `begun(from, up=true, holding=true)`: a relaunched player has no window yet, so the pause
    /// key cannot be posted (`ffplay_window.rs::video_key_pause`).
    /// `video_retire.rs::settle_pending_hold` posts it once a window exists and rebases the hold
    /// on `transport_clock` via `held`; a play press clears it via `released`
    /// (`pin_playback.rs::toggle_pinned_playback`).
    pub(super) pending_hold: bool,
    /// Film track drag aim: `Some(seconds)` (0..=duration, from `pin_input.rs::pin_seconds_at`)
    /// while a track press/drag is active; painted as the playhead instead of `pin_playhead`
    /// (`paint.rs`) and not a seek until release (`pinned_transport_release` ->
    /// `seek_pinned_playback`). Cleared when the seek lands (`begun`/`sought`) or capture is lost.
    pub(super) seeking: Option<f64>,
    /// Transport-bar part under the pointer / pressed by it
    /// (`src/text/pin_chrome/transport.rs::TransportPart`).
    pub(super) hovered: Option<pin_chrome::TransportPart>,
    pub(super) pressed: Option<pin_chrome::TransportPart>,
    /// Subtitle track shown, as a subtitle-relative index (0-based among subtitle streams only;
    /// `media_types.rs::SubtitleStreams`), or `None` for a file with no subtitles / unread header.
    /// Initialized from `video_subtitles(path).chosen()` (`dimensions.rs`); kept here because the
    /// player reports nothing back. On relaunch it selects the copied subtitle file
    /// (`video_launch.rs::subtitle_filter`) and is passed to `add_the_subtitles_to_the_player`
    /// for mpv (`video_subtitle_copy(path, track)`). `next_subtitle` is the non-mpv fallback in
    /// `step_pinned_subtitle`; mpv steps via `mpv_ipc::cycle_subtitles`.
    pub(super) subtitle: Option<usize>,
}

impl PinTransport {
    /// Record a player relaunch: `from` = file second it starts at, `up` = a player process
    /// exists (`pid != 0`), `holding` = start held.
    ///
    /// `started = up.then_some((now, from))`; `paused_at = holding.then_some(from)` so the bar
    /// stays at `from` while a held player has no window; `pending_hold = holding && up` because a
    /// hold owed to a not-yet-windowed player must be delivered later
    /// (`video_retire.rs::settle_pending_hold`). Clears `seeking`.
    pub(super) fn begun(&mut self, from: f64, up: bool, holding: bool) {
        self.started = up.then_some((Instant::now(), from));
        self.paused_at = holding.then_some(from);
        self.pending_hold = holding && up;
        self.seeking = None;
    }

    /// Record a hold at `at` seconds (pause key/pipe accepted, engine paused, loop-end hold, or
    /// delivery of `pending_hold` by `video_retire.rs::settle_pending_hold`).
    ///
    /// `started` is kept: a key/pipe-held player keeps running, so resume is a release key rather
    /// than a new player (`ffplay_window.rs::video_key_pause`; `toggle_pinned_playback`). Clears
    /// `pending_hold` (the hold is delivered) and `seeking`.
    pub(super) fn held(&mut self, at: f64) {
        self.paused_at = Some(at);
        self.pending_hold = false;
        self.seeking = None;
    }

    /// Record a release at `at` seconds: playback continues from there.
    ///
    /// Rebases `started` to `(now, at)` because position is `started.1 + elapsed`
    /// (`transport_clock`, wrapped by `duration`): keeping the old start would add the whole hold
    /// length to the playhead at resume. `at` is exact because the player held still while held.
    /// Clears `paused_at`, `pending_hold` (an undelivered hold must never reach a released player)
    /// and `seeking`.
    pub(super) fn released(&mut self, at: f64) {
        self.started = Some((Instant::now(), at));
        self.paused_at = None;
        self.pending_hold = false;
        self.seeking = None;
    }

    /// Record that the player is gone (or a pass ended with no player left), last at `at` seconds.
    ///
    /// `started = None` stops claiming playback; `paused_at = Some(at)` keeps the stopped second
    /// so the bar shows it and a play press starts from there; clears `pending_hold` (no player to
    /// deliver it to) and `seeking`. Callers: `pin_playback.rs::hold_pinned_player_without_a_key`
    /// and `video_retire.rs::{settle_pinned_transport, loop_ended_pinned_player}`. Writes through
    /// state because the process is the only observable fact and every field here is an assertion
    /// (`settle_pinned_transport`).
    pub(super) fn player_gone(&mut self, at: f64) {
        self.started = None;
        self.paused_at = Some(at);
        self.pending_hold = false;
        self.seeking = None;
    }

    /// Record an in-place seek to `to` seconds (media engine `video_player::seek`, or mpv
    /// `mpv_ipc::seek_absolute` on `Video`).
    ///
    /// Moves `paused_at` to `to` when held so the hold stays at the new position; leaves
    /// `pending_hold` untouched; clears `seeking`. Non-mpv ffplay seeks relaunch instead (`begun`
    /// via `restart_pinned_player`).
    pub(super) fn sought(&mut self, to: f64) {
        if self.paused_at.is_some() {
            self.paused_at = Some(to);
        }
        self.seeking = None;
    }
}

/// Whether a transport bar behind a running player (`up`) should draw the pause glyph:
/// `up && started.is_some() && paused_at.is_none()`.
///
/// `started`/`paused_at` are this app's assertions and can outlive a dead player until
/// `video_retire.rs::settle_pinned_transport` calls `player_gone`; `up` is observed process
/// liveness supplied by the caller (`pin_playback.rs::pin_is_playing` passes `VIDEO_PID != 0`).
/// Native video and played pictures do not use this (see `pin_is_playing`).
pub(super) fn transport_playing(transport: &PinTransport, up: bool) -> bool {
    up && transport.started.is_some() && transport.paused_at.is_none()
}

/// Next subtitle track for the non-mpv route: `None` when `streams == 0`; else `current` wrapped
/// through `0..streams` (`None` -> 0), in subtitle-relative numbering (zero-based among subtitle
/// streams only; `media_types.rs::SubtitleStreams`), not the container's global stream index.
///
/// With one stream an existing choice wraps to itself, so `step_pinned_subtitle` sees no change
/// and does nothing. A file with no subtitles returns `None` so no subtitle file is named
/// (`SubtitleStreams::chosen`). mpv steps tracks over its pipe (`mpv_ipc::cycle_subtitles`)
/// instead of using this.
pub(super) fn next_subtitle(current: Option<usize>, streams: usize) -> Option<usize> {
    (streams > 0).then(|| current.map_or(0, |index| (index + 1) % streams))
}

/// Playback pace of a pinned picture that plays (GIF/APNG/animated WebP): detected file pace plus
/// slider/wheel state; no player reports this (`PinFps::pace`, `ramp_pin_fps`).
#[derive(Clone, Copy, Default)]
pub(super) struct PinFps {
    /// Detected file pace in frames/s (`animation_frames::timeline(path).rate()`); `0.0` for
    /// non-animated pins. Used by `pace()` when `wanted` is `None`.
    pub(super) detected: f64,
    /// Requested pace in whole frames/s; `None` = use `detected`. Written by `set_pin_fps` and
    /// `ramp_pin_fps` (wheel glide); cleared by `reset_pin_fps`.
    pub(super) wanted: Option<u32>,
    /// Whether the FPS slider popup is open (`toggle_pin_fps` / `close_pin_fps`).
    pub(super) open: bool,
    /// Track-drag share 0.0..=1.0 the pointer dragged to; painted as the playhead during the drag
    /// (`pin_playback.rs::pin_frame_playhead`, read by `paint.rs`). On release the frame from
    /// `pin_frame_share` settles the picture (`pinned_transport_release`).
    pub(super) seeking: Option<f64>,
    /// Frame of the file `seeking` maps to (`pin_frame_share`), cached so a drag move inside the
    /// same frame skips `show_the_frame_of_the_file`; also the frame printed over the track start
    /// during the drag (`src/ui/preview_window/paint.rs`,
    /// `src/text/pin_chrome/transport.rs::paint_frame_count`).
    pub(super) seeking_frame: Option<usize>,
    /// Whether the FPS slider knob is dragged: keeps `held` as the popup box (`pinned_fps_panel`)
    /// and marks the drag as owned until `pinned_fps_release`.
    pub(super) dragging: bool,
    /// Wheel-unit pace target (`WHEEL_FPS_UNITS_PER_FRAME` = `WHEEL_DELTA` = 120 units per
    /// frame/s, so one notch = 1 frame/s) while `ramp_pin_fps` glides toward it; `None` once
    /// landed or after a direct pace change.
    pub(super) target: Option<i64>,
    /// Glide position in `target` wheel units; read by `pace()` only while `target` is set, and
    /// rebased on direct pace changes (`set_pin_fps`, `set_pin_fps_target`, `reset_pin_fps`).
    pub(super) applied: i64,
    /// FPS popup box captured at drag start (`pinned_fps_panel` returns it while `dragging`), so
    /// a chrome/card layout change under the hand cannot move the groove away from the knob.
    pub(super) held: Option<pin_chrome::VolumePopup>,
}

impl PinFps {
    /// Current pace in whole frames/s: `fps_from_wheel_units(applied)` while a wheel glide has
    /// `target`; else `wanted.unwrap_or_else(|| detected.round().max(1.0) as u32).max(1)`.
    pub(super) fn pace(&self) -> u32 {
        if self.target.is_some() {
            return fps_from_wheel_units(self.applied);
        }
        self.wanted
            .unwrap_or_else(|| self.detected.round().max(1.0) as u32)
            .max(1)
    }
}

/// Kinds that draw a transport bar: `Video`, `NativeVideo`, and played pictures.
pub(super) fn pin_transport_kind(kind: Option<MediaType>) -> bool {
    matches!(kind, Some(MediaType::Video) | Some(MediaType::NativeVideo)) || is_played_picture(kind)
}

/// Whether the kind is a picture that plays with no player behind it: `AnimatedGif`,
/// `AnimatedApng`, or `AnimatedWebP`, decoded and drawn by this app.
///
/// Its bar seeks by frame (`pin_frame_share` / `src/formats/animation_frames.rs::timeline`), its
/// duration comes from the same walk (see `pin_install.rs` take-up), and its pace is this app's
/// own (`PinFps`).
pub(super) fn is_played_picture(kind: Option<MediaType>) -> bool {
    matches!(
        kind,
        Some(MediaType::AnimatedGif)
            | Some(MediaType::AnimatedApng)
            | Some(MediaType::AnimatedWebP)
    )
}

/// Whether `pin_index` builds a frame run for this kind: `AnimatedGif`, `AnimatedApng`, or
/// `AnimatedWebP` (must match the kind filter in `src/ui/preview_window/pin_index.rs::start`).
///
/// Checked before the whole-file walk `animation_frames::timeline` and `pin_index::start` in
/// `pin_install.rs::{install_pinned_media, take_up_pinned_picture, take_pin_relayout}`, so
/// engine-held sequences (HEIF/JXL) and films are never walked for a count the index cannot use.
pub(super) fn is_an_indexed_picture(kind: Option<MediaType>) -> bool {
    matches!(
        kind,
        Some(MediaType::AnimatedGif)
            | Some(MediaType::AnimatedApng)
            | Some(MediaType::AnimatedWebP)
    )
}

/// Whether the pinned transport bar has player-backed controls: true for `Video` and
/// `NativeVideo` (`pin_transport_kind`), false for played pictures (`is_played_picture`), whose
/// bar only has this app's own track/FPS/volume controls.
///
/// `PinnedPreview::transport_live` becomes `BarShape::interactive`
/// (`pin_input.rs::PinnedTransportBar`); played pictures use `transport_controllable` for the
/// app-owned frame hold/release instead.
pub(super) fn pin_transport_live(kind: Option<MediaType>) -> bool {
    // Played pictures are the exception: their bar has no player to pause/seek, only this app's
    // own track and far-end controls (see `is_played_picture`).
    !is_played_picture(kind) && pin_transport_kind(kind)
}

/// Whether a pinned window's chrome is drawn over the media and shows/hides with the pointer;
/// identical to `pin_chrome_layout.rs::pin_overlay_chrome` (`PinnedPreview::overlay` and
/// `hides_chrome` are the same bool).
///
/// CONTRACT: `Some(EngineSvg | EngineFont)` -> `!page_runs` (a running WebView page is a window
/// in front, not a thumbnail the pin paints over); other non-engine kinds -> `pin_frame == Shaped`;
/// `None` -> false. Collapse to bubble is not part of this answer (consumers check `collapsed`).
pub(super) fn pin_hides_chrome(
    kind: Option<MediaType>,
    page_runs: bool,
    document_is_full: bool,
) -> bool {
    pin_overlay_chrome(kind, page_runs, document_is_full)
}

/// `app::seam::PIN_ZOOM_REGION` for the pin the wheel zooms (`pin_zoom_view`):
/// `pin.window_box()`, or `None`.
///
/// Published from the preview loop tick (`src/ui/preview_window/event_loop.rs::run_preview_window`)
/// for `src/shell/wheel_input.rs::wheel_hook_proc`, which reads only the published atomics and
/// takes no lock. Uses `pin_window::pin_state_try`: a held or poisoned `PIN_STATE` answers
/// `None` without blocking. `pin_zoom_view` excludes collapsed pins, kinds without a `PinZoom`,
/// and pins being dragged. For these overlay-chrome kinds `window_box()` is the media box
/// (`pin_overlay_chrome`).
pub(crate) fn pin_zoom_keep_alive_try() -> Option<(i32, i32, i32, i32)> {
    let pinned = pin_window::pin_state_try()?;
    let pin = pinned.pin()?;

    // Same predicate as the wheel's own zoom path: `pin_zoom_view` rejects a collapsed bubble,
    // kinds without a `PinZoom`, and pins with a drag under the hand.
    pin_zoom_view(pin)?;

    Some(pin.window_box())
}

/// `app::seam::MODELS_BAND` for a pinned model: `pin.content` (the media band), or `None` unless
/// `f3d_player::the_models_window` finds a model window and the pin is neither collapsed nor
/// dragged.
///
/// Published from the preview loop tick (`event_loop.rs::run_preview_window`), non-blocking like
/// `pin_zoom_keep_alive_try` (`pin_state_try`). `wheel_hook_proc` consults `MODELS_BAND` before
/// `PIN_ZOOM_REGION` because a model's wheel belongs to the f3d engine camera
/// (`f3d_player.rs::post_a_notch_to_the_model`) and a model has no `PinZoom` (`pin_zoom_view`).
/// The band, not `window_box()`: a model's chrome is drawn in bands around the media
/// (`pin_overlay_chrome` false).
pub(crate) fn the_models_band() -> Option<(i32, i32, i32, i32)> {
    f3d_player::the_models_window()?;
    let pinned = pin_window::pin_state_try()?;
    let pin = pinned.pin()?;
    (!pin.collapsed && pin.dragging.is_none()).then_some(pin.content)
}

/// Caption tooltip state: which caption button or written-line part the pointer rests on, its
/// rest timer, and what is currently painted. `default_app` names the Shell default program for
/// the pinned file.
///
/// `Previous`, `Next`, `Minimize`, `Maximize`, `Close` have no tooltip (`text_for` -> `None`);
/// named buttons are `OpenWith` (with `default_app`, only when non-empty), `OpenWithList`,
/// `AlwaysOnTop`, `FullMode` (names the mode a press switches to), `Detach`. `default_app` is
/// filled asynchronously per take-up (`pin_walk.rs::ask_pin_open_with` -> `PinPlanned::OpenWith`
/// -> `event_loop.rs`) and looked up once per file rather than per repaint.
#[derive(Clone, Default)]
pub(super) struct PinTooltip {
    /// Shell-friendly default program name for the pinned file's format; empty until the
    /// planner's `PinPlanned::OpenWith` lands or when no association exists.
    pub(super) default_app: String,
    /// Caption button the pointer rests on, and when the hover began (`since`); paired with
    /// `shown`. A name is written only after `PIN_TOOLTIP_DELAY` of rest, so crossing the caption
    /// leaves no trail of words.
    pub(super) button: Option<pin_chrome::CaptionButton>,
    pub(super) since: Option<Instant>,
    /// Button whose tooltip is painted now: `button` with a non-empty `text_for` and rested at
    /// least `PIN_TOOLTIP_DELAY`; `None` otherwise. Compared each tick to detect changes.
    pub(super) shown: Option<pin_chrome::CaptionButton>,
    /// Caption written-line part under the pointer (`pin_chrome::CaptionTextPart::Filename` or
    /// `Detail`); paired with `text_since`. Same `PIN_TOOLTIP_DELAY` as buttons.
    pub(super) text: Option<pin_chrome::CaptionTextPart>,
    /// When `text` was first hovered; `None` when `text` is `None`.
    pub(super) text_since: Option<Instant>,
    /// Written-line part whose tooltip is painted now: `text` once rested at least
    /// `PIN_TOOLTIP_DELAY`; `None` otherwise.
    pub(super) text_shown: Option<pin_chrome::CaptionTextPart>,
}

/// Tooltip hover delay for caption buttons and written-line parts.
/// UNIT: milliseconds; 500 ms of rest before the name appears.
pub(super) const PIN_TOOLTIP_DELAY: Duration = Duration::from_millis(500);

impl PinTooltip {
    /// Whether a tooltip is being waited for or shown: any of `button`, `shown`, `text`,
    /// `text_shown` is set. Read by `pin_chrome_layout.rs::the_pin_asks_the_pointer` (via
    /// `a_pin_asks_the_pointer`) to keep the short tick cadence while a tooltip timer runs.
    pub(super) fn is_asking(&self) -> bool {
        self.button.is_some()
            || self.shown.is_some()
            || self.text.is_some()
            || self.text_shown.is_some()
    }

    /// `refresh_with_text(button, None, now)`. Production caller is the collapsed-pin branch of
    /// `pin_chrome_layout.rs::refresh_pin_chrome`, clearing the caption tooltip. Returns true
    /// when the shown tooltip changed.
    pub(super) fn refresh(
        &mut self,
        button: Option<pin_chrome::CaptionButton>,
        now: Instant,
    ) -> bool {
        self.refresh_with_text(button, None, now)
    }

    /// Update hovered targets and shown tooltips from the tick's `button` and `text`; returns
    /// true when `shown`/`text_shown` changed (repaint owed). No clock inside: `now` is the tick.
    ///
    /// Caller `refresh_pin_chrome` passes `button` only while the cursor is in the caption band
    /// and `pin.hovered` agrees, and `text` from `caption_text_tooltip_target`; the tick runs
    /// because a departed pointer sends no moves.
    pub(super) fn refresh_with_text(
        &mut self,
        button: Option<pin_chrome::CaptionButton>,
        text: Option<pin_chrome::CaptionTextPart>,
        now: Instant,
    ) -> bool {
        // At most one target: the written line wins over a not-yet-cleared button hover.
        let (button, text) = if text.is_some() {
            (None, text)
        } else {
            (button, None)
        };
        if self.button != button {
            self.button = button;
            self.since = button.map(|_| now);
        }
        if self.text != text {
            self.text = text;
            self.text_since = text.map(|_| now);
        }

        // Shown target: current target after resting >= PIN_TOOLTIP_DELAY; buttons need text_for.
        let showing = if text.is_none() {
            self.button
                .filter(|button| self.text_for(*button).is_some())
                .filter(|_| {
                    self.since
                        .is_some_and(|since| now.duration_since(since) >= PIN_TOOLTIP_DELAY)
                })
        } else {
            None
        };
        let text_showing = if button.is_none() {
            self.text.filter(|_| {
                self.text_since
                    .is_some_and(|since| now.duration_since(since) >= PIN_TOOLTIP_DELAY)
            })
        } else {
            None
        };

        // WHY compare before overwriting: leaving a naming target is a change too (the tooltip
        // must clear); treating both empty as "nothing" would leave stale words on the caption.
        if showing == self.shown && text_showing == self.text_shown {
            return false;
        }

        self.shown = showing;
        self.text_shown = text_showing;
        true
    }

    /// Tooltip text for `button`, or `None` when the button has no name: `Previous`, `Next`,
    /// `Minimize`, `Maximize`, `Close` (self-explanatory glyphs), and `OpenWith` while
    /// `default_app` is empty (nothing to print). Named: `OpenWith` ->
    /// `pin.caption.open_with` with `{app}`, `OpenWithList` -> `pin.caption.open_with_list`,
    /// `AlwaysOnTop` -> `tray.pin_always_on_top`, `FullMode` -> `tray.preview_mode` when
    /// `the_pinned_document_is_full()` else `tray.pdf_full_mode`, `Detach` -> `pin.menu.detach`.
    pub(super) fn text_for(&self, button: pin_chrome::CaptionButton) -> Option<String> {
        match button {
            pin_chrome::CaptionButton::OpenWith if !self.default_app.is_empty() => {
                Some(crate::lang::trf!("pin.caption.open_with", app => self.default_app))
            }
            pin_chrome::CaptionButton::OpenWithList => {
                Some(crate::lang::tr!("pin.caption.open_with_list"))
            }
            pin_chrome::CaptionButton::AlwaysOnTop => {
                Some(crate::lang::tr!("tray.pin_always_on_top"))
            }
            // Names the mode a press switches to (same keys as
            // `pin_bubble.rs::bubble_menu_row_label`); the highlight already shows the current mode.
            pin_chrome::CaptionButton::FullMode if the_pinned_document_is_full() => {
                Some(crate::lang::tr!("tray.preview_mode"))
            }
            pin_chrome::CaptionButton::FullMode => Some(crate::lang::tr!("tray.pdf_full_mode")),
            pin_chrome::CaptionButton::Detach => Some(crate::lang::tr!("pin.menu.detach")),
            _ => None,
        }
    }
}

/// Cache of Shell default-app names keyed by `shell_format(path)` (".ext" or lowercased whole
/// name); filled by `default_app_name`, cleared by `clear_app_names`. Empty strings cache "no
/// association".
///
/// WHY: Shell association lookups are unbounded; every pin take-up (`pin_install.rs`) and walk
/// step asks (`pin_walk.rs::ask_pin_open_with` -> `answer_pin_job`), so a format is asked once per
/// run until evicted at `APP_NAMES_LIMIT` or away flush.
pub(super) static APP_NAMES: Lazy<Mutex<HashMap<String, String>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// Max keys in `APP_NAMES`. At the cap `default_app_name` evicts an arbitrary key
/// (`HashMap::keys().next()`), not LRU. Bound analogous to `pin_navigation::FOLDER_LIMIT` for
/// folder lists: a long session does not accumulate one format per window unboundedly.
pub(super) const APP_NAMES_LIMIT: usize = 64;

/// Clear `APP_NAMES` and release its capacity; called by
/// `src/ui/preview_window.rs::flush_the_memory_caches` <- `src/app/away_flush.rs::flush_the_caches`.
/// The next `default_app_name` asks the Shell again per format.
pub(crate) fn clear_app_names() {
    if let Ok(mut names) = APP_NAMES.lock() {
        names.clear();
        names.shrink_to_fit();
    }
}

/// Shell-friendly default-app name for `path`'s format, or empty string when unassociated.
/// Cached in `APP_NAMES` under `shell_format(path)`.
///
/// CONTRACT: `APP_NAMES` is not held across the Shell call `ask_default_app_name`; at
/// `APP_NAMES_LIMIT` one arbitrary key is evicted before insert; empty answers are cached too.
/// Called on the pin planner thread (`pin_walk.rs::answer_pin_job`, `PinJob::OpenWith`).
pub(super) fn default_app_name(path: &Path) -> String {
    let format = shell_format(path);

    if let Ok(names) = APP_NAMES.lock() {
        if let Some(name) = names.get(&format) {
            return name.clone();
        }
    }

    // SAFETY: `path` is this app's own file path; `ask_default_app_name` builds and frees all
    // FFI buffers itself (see `ask_association`).
    let name = unsafe { ask_default_app_name(path) };

    if let Ok(mut names) = APP_NAMES.lock() {
        if names.len() >= APP_NAMES_LIMIT {
            // Arbitrary eviction: this is a cache of per-run Shell answers, so dropping any key
            // only costs a later re-ask, never a wrong name for the format being looked up.
            if let Some(dropped) = names.keys().next().cloned() {
                names.remove(&dropped);
            }
        }
        names.insert(format, name.clone());
    }

    name
}

/// `APP_NAMES` key for `path`: lowercased `.extension`, or the lowercased whole file name when
/// `Path::extension()` is `None` (e.g. `.gitignore` has no extension; extensionless files).
///
/// WHY whole name for extensionless files: they are not one format, and a shared empty key would
/// put one file's association on another file's button. A path with no file name -> empty string.
pub(super) fn shell_format(path: &Path) -> String {
    let name = path
        .file_name()
        .map(|name| name.to_string_lossy().to_lowercase())
        .unwrap_or_default();

    match path.extension() {
        Some(extension) => format!(".{}", extension.to_string_lossy().to_lowercase()),
        None => name,
    }
}

/// Friendly Shell default-app name for `path`'s association (`ASSOCSTR_FRIENDLYAPPNAME`), or
/// empty string when none. Wraps `ask_association`; caller `default_app_name` caches per format.
///
/// Unbounded Shell work: called on the pin planner thread (`pin_walk.rs::answer_pin_job`), never
/// under the pin lock and never per repaint.
///
/// # Safety
/// No caller precondition beyond a valid `&Path`; all FFI buffers are local (see
/// `ask_association`).
pub(super) unsafe fn ask_default_app_name(path: &Path) -> String {
    ask_association(path, ASSOCSTR_FRIENDLYAPPNAME).unwrap_or_default()
}

/// One string from `path`'s Shell association for `what` (`ASSOCSTR`, e.g.
/// `ASSOCSTR_FRIENDLYAPPNAME`), or `None` when absent/empty/error.
///
/// Two `AssocQueryStringW` calls: first with a null output buffer to read the UTF-16 length, then
/// a buffer of that length; truncated at the first NUL. `what` is passed straight to the Shell
/// (same call for any `ASSOCSTR` string).
///
/// # Safety
/// `AssocQueryStringW` is an `extern "system"` FFI call; every pointer is owned by this call:
/// `wide` is a NUL-terminated UTF-16 `Vec<u16>` built from `crate::paths::plain_path(path)`,
/// `buffer` owns `length` UTF-16 units for the second call, and `length` is a valid `&mut u32`.
/// `path` is only borrowed to build `wide`.
pub(super) unsafe fn ask_association(path: &Path, what: ASSOCSTR) -> Option<String> {
    let wide: Vec<u16> = std::ffi::OsStr::new(&plain_path(path))
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();
    let file = PCWSTR(wide.as_ptr());

    let mut length = 0u32;
    let asked = AssocQueryStringW(
        ASSOCF_NONE,
        what,
        file,
        PCWSTR::null(),
        PWSTR::null(),
        &mut length,
    );
    if asked.is_err() || length == 0 {
        return None;
    }

    let mut buffer = vec![0u16; length as usize];
    let answered = AssocQueryStringW(
        ASSOCF_NONE,
        what,
        file,
        PCWSTR::null(),
        PWSTR(buffer.as_mut_ptr()),
        &mut length,
    );
    if answered.is_err() {
        return None;
    }

    buffer.truncate(
        buffer
            .iter()
            .position(|unit| *unit == 0)
            .unwrap_or(buffer.len()),
    );
    (!buffer.is_empty()).then(|| String::from_utf16_lossy(&buffer))
}
