//! Pin chrome state/geometry (caption, transport bar, bubble), pointer-near tracking, and the
//! pin's volume level ownership/settling.

use super::pin_trace::note_pin_trace;
use super::playback_trace::note_playback_trace;
use super::*;

/// Pin chrome sizes; UNIT: logical px, scaled via `logical_px(dpi, ...)`: caption strip height
/// (`pinned_caption_height`, 0 for `Audio`), transport strip height (`pinned_transport_height`,
/// 0 when `transport_bar` is false), collapsed bubble diameter (`PIN_BUBBLE_PIXELS`, min 16 px).
pub(super) const PIN_CAPTION_PIXELS: f32 = 30.0;
pub(super) const PIN_TRANSPORT_PIXELS: f32 = 30.0;
pub(super) const PIN_BUBBLE_PIXELS: f32 = 44.0;
/// Pointer-near reach for a chrome strip; UNIT: logical px (`logical_px(dpi, ...).max(1)`), used
/// by `pin_chrome_near` and `refresh_pin_volume`'s panel margin.
/// WHY no fade: `PinChrome` carries one boolean per strip and `pin_chrome_strips` draws a strip
/// whole or not at all; there is no half-shown state.
/// Test-only arrival window: `PIN_CHROME_ARRIVAL_SECONDS`.
pub(super) const PIN_CHROME_NEAR_PIXELS: f32 = 24.0;
/// Test-only arrival window length; UNIT: seconds (used by `PinChrome::on_arrival`). Production
/// never arms a timed arrival: hides-chrome pins start `PinChrome::hidden()`, band kinds `PinChrome::always()`.
#[cfg(test)]
pub(super) const PIN_CHROME_ARRIVAL_SECONDS: f32 = 1.5;
/// Per-pin volume state: applied level, wheel glide, kind split and popup/drag flags.
///
/// CONTRACT: `level`/`audio` belong to this pin window; `pin_volume_taken_up` initialises them via
/// `pin_level_for` (same kind -> pin's own level; other kind -> `kept` when Remember says so, else
/// the tray setting for the kind). Ordinary pin: `remember_pin_volume` writes in-memory `CONFIG`
/// under `Volume → Audio/Video → Remember Level` (`remember_*_volume`), and
/// `save_remembered_pin_volume` writes the file on settle — only when that switch is on. Detached
/// window: never writes shared CONFIG or the file, and ignores tray changes (`tray_volume_moved`
/// early-returns); its per-kind levels live in `src/app/detach.rs::detached_volume` /
/// `remember_the_detached_windows_level` (read by `current_*_volume`).
#[derive(Clone, Copy, Default)]
pub(super) struct PinVolume {
    /// Which kind this level belongs to: `true` = sound card (`Volume → Audio`), `false` = every
    /// other kind (`Volume → Video`).
    /// CONTRACT: `pin_level_for` returns this pin's `level` only when `holding.audio == audio`; a file
    /// of the other kind resolves via `kept` (Remember on) or the tray setting for that kind.
    pub(super) audio: bool,
    /// Applied level, `0..=100` percent: drawn in popup/bar and told to the player. Wheel notches
    /// move `target`; `ramp_pin_volume` glides this toward it.
    pub(super) level: u32,
    /// Wheel target in wheel units: `WHEEL_LEVEL_UNITS_PER_PERCENT` (24) per percent, one
    /// `WHEEL_DELTA` (120) notch = 5%. `Some` while `ramp_pin_volume` glides `level`/`applied`
    /// toward it; cleared on landing or by a direct `set_pin_volume`.
    pub(super) target: Option<u32>,
    /// Glide position in wheel units (1/24 percent); meaningful while `target` is `Some`, otherwise
    /// re-based to `level * WHEEL_LEVEL_UNITS_PER_PERCENT`.
    pub(super) applied: u32,
    /// `(audio_kind, level)` left behind when the pin walked to the other kind; lets a walk back
    /// restore that kind's level.
    /// CONTRACT: written by `pin_volume_taken_up` only when `pin_level_is_remembered(holding.audio)`;
    /// read by `pin_level_for` only when the stored kind matches the requested kind and that kind's
    /// Remember row is still on. Switch off -> never stored or read.
    pub(super) kept: Option<(bool, u32)>,
    /// Claim of the level the current player has been told/took (set to `level` when the pin's player
    /// begins, and when a live write lands). A level is owed while `playing_at != level`:
    /// `settle_pin_volume` skips the player match when equal (after quiet clear/flush/save);
    /// `PinLevelSettling::OwedToTheNextPlayer` leaves it stale so
    /// `src/ui/preview_window/ffplay_window.rs::pinned_level_is_owed_to_the_next_player` stays true.
    /// The bar and popup draw `level`, never this.
    pub(super) playing_at: u32,
    /// Whether the volume popup is open.
    pub(super) open: bool,
    /// Whether the knob is held/dragged. INVARIANT: while true, `refresh_pin_volume` never closes the
    /// popup and `tray_volume_moved` ignores tray rows — the hand owns the level.
    pub(super) dragging: bool,
    /// Popup box (`pin_chrome::VolumePopup`) captured at drag start; `pinned_volume_panel` returns it
    /// verbatim while `dragging`, so a mid-drag re-layout cannot move the groove under the pointer.
    pub(super) held: Option<pin_chrome::VolumePopup>,
    /// Whether `level` is still owed to the current player; set by `pin_level_is_immediate()` (media
    /// engine, mpv route, running ffplay mixer) and drained once per tick by `flush_pin_volume_level`,
    /// coalescing a drag/wheel burst to the latest level.
    pub(super) pending: bool,
    /// Settle countdown in preview loop ticks (`PIN_VOLUME_SETTLE_TICKS` restarted on every change).
    /// Decremented per tick by `settle_pin_volume_after_quiet`; at 1, held while a wheel glide is
    /// pending (`pin_volume_target_pending`), else cleared and `settle_pin_volume` runs.
    pub(super) quiet: u32,
}

/// Apply `change` to the pin that is up, if any; no-op when no pin is up or `PIN_STATE` is poisoned
/// (`src/ui/preview_window/pin_window.rs::pin_state` reads poison as no pin).
pub(super) fn with_pin(change: impl FnOnce(&mut PinnedPreview)) {
    if let Some(mut pinned) = pin_state() {
        if let Some(pin) = pinned.pin_mut() {
            change(pin);
        }
    }
}

/// `audio = false` (`Volume → Video`) level for the standing pin: `pinned_level(false)`; no pin ->
/// tray setting for the kind (`current_video_volume`, or the detached per-kind level). Used by
/// `src/ui/preview_window/pin_playback.rs::relaunch_pinned_player`,
/// `adopt_the_hovered_film_in_the_host` and `src/ui/preview_window/pin_bubble.rs`'s volume mark.
pub(super) fn pinned_volume_level() -> u32 {
    pinned_level(false)
}

/// Level the current pin plays a file of kind `audio` at (`true` = sound; `false` = every other kind,
/// i.e. `Volume → Video`).
/// CONTRACT: `pin_level_for(pin.volume, audio)`; no pin -> tray setting for the kind
/// (`current_audio_volume` / `current_video_volume`).
/// WHY kinds stay apart: a sound's level must not leak onto a film (tray `Volume → Video` defaults
/// to 0%/silent); `PinVolume::kept` handles the walk-back only when Remember Level is on.
pub(super) fn pinned_level(audio: bool) -> u32 {
    pin_level_for(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.volume)),
        audio,
    )
}

/// Resolve the level for requested kind `audio` from an optional held `PinVolume`; single source for
/// `pinned_level` and `pin_volume_taken_up`.
/// ORDER:
/// 1. `holding.audio == audio` -> `holding.level` (pin's own level for its current kind).
/// 2. detached -> `tray()` (`current_*_volume` -> `src/app/detach.rs::detached_volume`: this window's
///    own remembered per-kind level, seeded at detach and moved only by its own knob; config fallback).
/// 3. `holding.kept == Some((kind, level))` with `kind == audio` and
///    `pin_level_is_remembered(audio)` -> `level`.
/// 4. else -> `tray()` setting for the kind.
pub(super) fn pin_level_for(holding: Option<PinVolume>, audio: bool) -> u32 {
    let tray = || {
        if audio {
            current_audio_volume()
        } else {
            current_video_volume()
        }
    };

    let Some(holding) = holding else {
        return tray();
    };

    if holding.audio == audio {
        return holding.level;
    }

    // Detached window: `tray()` resolves through `current_*_volume` ->
    // `src/app/detach.rs::detached_volume` (this window's own remembered per-kind level, seeded at
    // detach), never `kept` or the shared setting.
    if crate::app::detach::is_detached() {
        return tray();
    }

    match holding.kept {
        Some((kind, level)) if kind == audio && pin_level_is_remembered(audio) => level,
        _ => tray(),
    }
}

/// Initial `PinVolume` for a take-up on kind `audio` from the previous pin's `holding` (`None` for a
/// first pin).
/// CONTRACT: `level = pin_level_for(holding, audio)`, `playing_at = level`; `kept` = previous
/// `(holding.audio, holding.level)` iff `pin_level_is_remembered(holding.audio)`, else `None`; other
/// fields default. Detached: also records `level` via
/// `src/app/detach.rs::remember_the_detached_windows_level(audio, level)`.
/// Caller `src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts` skips this for a
/// same-kind carry (`carried.volume.audio == audio_kind`); this handles a first pin or a kind walk.
pub(super) fn pin_volume_taken_up(holding: Option<PinVolume>, audio: bool) -> PinVolume {
    let level = pin_level_for(holding, audio);
    // `kept` records the level being left only when Remember Level is on for the kind being left
    // (`pin_level_is_remembered(holding.audio)`); otherwise the knob does not survive a kind walk.
    let kept = holding.and_then(|holding| {
        pin_level_is_remembered(holding.audio).then_some((holding.audio, holding.level))
    });

    let taken = PinVolume {
        audio,
        level,
        playing_at: level,
        kept,
        ..Default::default()
    };
    if crate::app::detach::is_detached() {
        crate::app::detach::remember_the_detached_windows_level(audio, taken.level);
    }
    note_playback_trace!(
        "volume takeup audio {} level {} kept {}",
        u8::from(audio),
        taken.level,
        u8::from(taken.kept.is_some())
    );
    taken
}

/// Whether `Remember Level` is on for kind `audio`: `config.remember_audio_volume` /
/// `config.remember_video_volume` (tray `Volume → Audio/Video → Remember Level`).
/// CONTRACT: poisoned `CONFIG` -> `false`. Gates `PinVolume::kept` write/read
/// (`pin_volume_taken_up`, `pin_level_for`).
pub(super) fn pin_level_is_remembered(audio: bool) -> bool {
    CONFIG
        .lock()
        .map(|config| {
            if audio {
                config.remember_audio_volume
            } else {
                config.remember_video_volume
            }
        })
        .unwrap_or(false)
}

/// A tray `Volume → Audio/Video` row was moved (`PreviewMessage::TrayVolume` or a config-reload diff):
/// apply the row's new level to the standing pin of that kind now.
/// ORDER:
/// 1. detached window -> no-op.
/// 2. `pin.volume.dragging` -> no-op (hand owns the knob; publishers must not move the thumb).
/// 3. `pin.volume.audio == audio` -> `set_pin_volume(row_level)` then `settle_pin_volume()`, the same
///    road as a drag/release (live players told via `pending`/`flush_pin_volume_level` or mpv/engine
///    arms; ffplay-video settle via `pin_level_settled_by`).
/// 4. else if no pin is up (`!pinned()`) and `current_media_type()` matches the row ->
///    `ask_the_ffplay_its_level(row_level)` (gated by `ffplay_holds_the_level`: only an FFmpeg
///    player's mixer session is told; mpv/media-engine hovers read the setting at player start).
///
/// The other kind's pin is untouched: a sound's row is not a hand on a film (`pinned_level`).
/// WHY: otherwise a standing pin keeps its take-up level until reopened, reading as a dead tray row.
pub(super) fn tray_volume_moved(audio: bool) {
    // Detached window's volume is its own: no tray row or config reload reaches it
    // (`src/app/detach.rs::detached_volume`).
    if crate::app::detach::is_detached() {
        note_playback_trace!("volume tray audio {} detached left alone", u8::from(audio));
        return;
    }

    let held = pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.volume.dragging));
    let row_level = if audio {
        current_audio_volume()
    } else {
        current_video_volume()
    };
    note_playback_trace!(
        "volume tray audio {} level {} dragging {}",
        u8::from(audio),
        row_level,
        u8::from(held == Some(true))
    );
    // Dragging hand owns the level: a tray row or config reload must not move the thumb under it.
    if held == Some(true) {
        note_playback_trace!(
            "volume tray audio {} level {} dragging 1 left to the hand",
            u8::from(audio),
            row_level
        );
        return;
    }

    let kind = pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.volume.audio));
    if kind == Some(audio) {
        set_pin_volume(row_level);
        settle_pin_volume();
        return;
    }

    // Hover path: no pin up and the hovered kind matches the row -> ask the ffplay mixer at once
    // (`ask_the_ffplay_its_level`, itself gated by `ffplay_holds_the_level`).
    let on_screen = current_media_type();
    let row = if audio {
        Some(MediaType::Audio)
    } else {
        Some(MediaType::Video)
    };
    if !pinned() && on_screen == row {
        ask_the_ffplay_its_level(row_level);
    }
}

/// Whether the pin that is up has its volume popup open and is not collapsed
/// (`pin.volume.open && !pin.collapsed`).
/// CONTRACT: input to `src/ui/preview_window/video_playback.rs::player_order` (player raise held off
/// while any strip/popup/menu is up; checked by
/// `src/ui/preview_window/ffplay_window.rs::apply_noactivate_to_hwnd` and
/// `src/ui/preview_window/video_playback.rs::ensure_video_window_topmost`), and
/// `bring_the_video_window_to_the_front` raises the pin instead of the player so the popup stays over
/// the band the player's window occupies.
pub(super) fn pin_volume_open() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.volume.open && !pin.collapsed))
        .unwrap_or(false)
}

/// Applied level of the pin that is up (`pin.volume.level`), `None` with no pin. Used by the wheel
/// notch base (`src/ui/preview_window/event_loop.rs`), drag logging (`src/ui/preview_window/pin_input.rs`)
/// and `settle_pinned_audio_volume`; popup and button read this same level.
pub(super) fn pin_volume_level() -> Option<u32> {
    pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.volume.level))
}

/// Whether the pin that is up shows any chrome strip: `!pin.collapsed && (pin.chrome.caption ||
/// pin.chrome.bar)`.
/// CONTRACT: input to `src/ui/preview_window/video_playback.rs::player_order`; a player raise is held
/// off while true (`src/ui/preview_window/ffplay_window.rs::apply_noactivate_to_hwnd`,
/// `src/ui/preview_window/video_playback.rs::ensure_video_window_topmost`), generalizing
/// `pin_volume_open`. Strips are layered child windows over the band
/// (`src/ui/preview_window/pin_chrome_strips.rs`), so a raise would bury them. `event_loop.rs`
/// answers true by putting the player under the pin or re-raising the pin when the player stands over
/// it (AOT pins).
pub(super) fn pin_chrome_up() -> bool {
    pin_state()
        .and_then(|pinned| {
            pinned
                .pin()
                .map(|pin| !pin.collapsed && (pin.chrome.caption || pin.chrome.bar))
        })
        .unwrap_or(false)
}

/// Close the volume popup, clearing `open`/`dragging`/`held`. Returns previous `open` (repaint owed
/// when true; e.g. `pin_input.rs` press-away, `event_loop.rs` `PreviewMessage::PinBox`, swap/install).
pub(super) fn close_pin_volume() -> bool {
    let mut closed = false;
    if let Some(mut pinned) = pin_state() {
        if let Some(pin) = pinned.pin_mut() {
            closed = pin.volume.open;
            pin.volume.open = false;
            pin.volume.dragging = false;
            pin.volume.held = None;
        }
    }

    closed
}

/// `playing` input for `video_loop_tick` (`src/ui/preview_window/event_loop.rs`), for a caller with
/// no transport in hand.
/// CONTRACT: `false` while `src/ui/preview_window/pin_film_host.rs::pin_handover_armed()` (hosted
/// handover wait: player is begun paused on the hover's frame via
/// `src/ui/preview_window/video_launch.rs::mpv_args` hold;
/// `VideoLoopAction::Held` rebases instead of rewinding); else `pin_is_playing(&pin.transport)` when
/// a pin is up; `true` when no pin is up (a hover has no transport to be held; mpv's loop is the
/// app's, ffplay's `-loop 0` self-loops unless seeked).
pub(super) fn pin_is_playing_current() -> bool {
    // Handover wait holds the film whatever transport says:
    // `src/ui/preview_window/pin_playback.rs::begin_the_adopted_film_in_the_host` ->
    // `begin_the_pinned_film_at_the_hovers_frame` starts the player paused on the hover's frozen frame
    // (`--pause`), so `false` keeps `video_loop_tick` on `Held` instead of rewinding under the wait.
    if pin_film_host::pin_handover_armed() {
        return false;
    }

    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin_is_playing(&pin.transport)))
        .unwrap_or(true)
}

/// Whether the pin must ask for its claimed keyboard again: `claimed && !has_focus`.
/// CONTRACT: `claimed` = `src/ui/preview_window/pin_window.rs::pin_claims_the_keyboard()`;
/// `has_focus` = `pin_is_focused()` (live `GetFocus == pinned_window`, false with no pin).
/// WHY: the claim is written on `pin_take_focus`'s answer (`take_keyboard`), not on the ask; a player
/// relaunch (every navigation/seek/resize) or a briefly activatable ffplay window
/// (`src/ui/preview_window/ffplay_window.rs`: created without `WS_EX_NOACTIVATE`, styled on monitor
/// passes) can take focus between ticks, and a pin that would go deaf to arrow keys must ask again.
pub(super) fn pin_keyboard_wanted_back(claimed: bool, has_focus: bool) -> bool {
    claimed && !has_focus
}

/// Ask for the claimed-but-lost pin keyboard back (`pin_take_focus` without a press).
/// SAFETY: `hwnd` must be the pin's real/preview window handle, valid for the Win32 focus/style calls
/// `pin_take_focus` forwards it to.
/// CONTRACT: returns `false` without asking when `src/engines/pdf_viewer.rs::pdf_autofocus`
/// (`Document → Pin Mode → Get Focused`) is on and the current media is `Pdf` with a live viewer for
/// the pin's window (`a_documents_band_is_the_viewers(kind, pinned_window())` -> `is_up_for`), or when
/// `pin_keyboard_wanted_back(pin_claims_the_keyboard(), pin_is_focused())` is false; else calls
/// `pin_take_focus(hwnd, &Win32PinWindow)` and returns `true` (asked, not necessarily granted:
/// `take_keyboard` records the claim only when `pin_is_focused()` answers true).
/// WHY PDF skip: `src/engines/pdf_viewer.rs::Host::take_the_caret` puts the caret in the viewer on reveal so wheel and
/// Ctrl+wheel go to the page; reclaiming for the pin would strip its keys.
pub(super) unsafe fn pin_ask_keyboard_back(hwnd: HWND) -> bool {
    // Skip only when `pdf_autofocus()` is on AND the current media is Pdf with a live viewer for the
    // pin's window (`a_documents_band_is_the_viewers`): the viewer holds the caret there. With the row
    // off no caret was put in the document, so the pin reclaims the keyboard for folder arrows.
    let owner = pinned_window();
    if !owner.is_invalid()
        && crate::engines::pdf_viewer::pdf_autofocus()
        && current_media_type_try()
            .is_some_and(|kind| a_documents_band_is_the_viewers(kind, owner.0 as isize))
    {
        return false;
    }

    if !pin_keyboard_wanted_back(pin_window::pin_claims_the_keyboard(), pin_is_focused()) {
        return false;
    }

    pin_take_focus(hwnd, &Win32PinWindow);
    true
}

/// Which strips of a pinned window's chrome are showing (`pin.hides_chrome` kinds only; band kinds
/// use `PinChrome::always`).
///
/// CONTRACT: `caption` and `bar` are independent (`pin_chrome_near` asks each strip); `bar` is also
/// forced on while the transport bar's Volume/Fps popup is open; both false while
/// `pin_chrome_is_held_down` or occluded (`pin_chrome_occluded`); `until` arms a test-only arrival
/// window showing both. No half-shown state: each strip is whole or absent (`pin_chrome_strips`).
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) struct PinChrome {
    /// Whether the caption strip is showing (set only when `pin.hides_chrome`; `always()` true,
    /// `hidden()` false).
    pub(super) caption: bool,
    /// Whether the transport bar strip is showing (`refresh_pin_chrome` forces true while
    /// `pin.transport_bar` and `pin.volume.open` or `pin.fps.open`).
    pub(super) bar: bool,
    /// End of the test-only arrival window (`PinChrome::on_arrival`); while `Some` and unexpired both
    /// strips show unless `pin_chrome_is_held_down` or `film_window_without_a_picture`. Production is
    /// always `None`.
    pub(super) until: Option<Instant>,
}

impl PinChrome {
    /// Test-only timed arrival chrome: both strips shown until `now + PIN_CHROME_ARRIVAL_SECONDS`,
    /// regardless of pointer. Production never calls this (`hidden()`/`always()` instead).
    #[cfg(test)]
    pub(super) fn on_arrival(now: Instant) -> Self {
        Self {
            caption: true,
            bar: true,
            until: Some(now + Duration::from_secs_f32(PIN_CHROME_ARRIVAL_SECONDS)),
        }
    }

    /// Chrome for a kind whose chrome is not pointer-asked (`!pin.hides_chrome`: Text/Archive/Peazip/
    /// full Pdf/Audio/None/EngineSvg+EngineFont with page running): both flags true, `until: None`;
    /// `refresh_pin_chrome` leaves it alone.
    /// What is actually drawn follows `pin.caption`/`pin.transport_bar`.
    pub(super) fn always() -> Self {
        Self {
            caption: true,
            bar: true,
            until: None,
        }
    }

    /// Hidden chrome: both strips off, `until: None`. Used for a new or kind-changed hides-chrome pin
    /// (`src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts`) and the hosted-film
    /// handover (`pin_film_host::settle_pin_handover`, `pin_lifecycle`); only the pointer asks a strip
    /// back (`refresh_pin_chrome`).
    pub(super) fn hidden() -> Self {
        Self {
            caption: false,
            bar: false,
            until: None,
        }
    }
}

/// Whether a hosted-film handover holds chrome down: `pin_film_host::pin_handover_armed()` (pin taken
/// up on a hover's film, waiting on the hosted player's first frame; pin window not yet on screen,
/// within `VIDEO_START_WAIT_SECS`).
/// Cheap path (no player IPC): hosted-player/frame reads (`the_hosted_player_is_drawing`,
/// `the_hosted_frame_is_up`) happen in `refresh_pin_chrome` (`film_window_without_a_picture`).
pub(super) fn pin_chrome_is_held_down() -> bool {
    pin_film_host::pin_handover_armed()
}

/// Run `refresh_pin_chrome(pin, Instant::now(), cursor_screen_point())` out of band; `false` with no
/// pin. Caller `event_loop.rs` (after a swap install) treats `true` as repaint owed; strips are synced
/// by the tick's chrome block (`refresh_pin_chrome`).
pub(super) fn refresh_the_pin_chrome_now() -> bool {
    let Some(mut pinned) = pin_state() else {
        return false;
    };
    let Some(pin) = pinned.pin_mut() else {
        return false;
    };
    refresh_pin_chrome(pin, Instant::now(), cursor_screen_point())
}

/// Per-tick chrome/hover poll for `pin`; returns whether anything changed (window owes repaint).
/// CONTRACT: updates `POINTER_NEAR_PIN` first (no return effect); returns true if any of strip
/// visibility (`shown`), volume popup closed (`closed`), card hover (`card`), playlist row (`playlist`),
/// card menu (`menu`), caption tooltip (`spoken`) or find-bar hover (`find`) changed. All polls are
/// evaluated unconditionally before the final OR (no short-circuit). Collapsed pins return early after
/// popup/menu/tooltip-clear only.
/// WHY cursor: a hidden strip is not a hit-test region, so no mouse message arrives when the pointer
/// nears it; strip position is read from `cursor` (screen coords); `pin.hovered` is used only for the
/// caption-button tooltip.
pub(super) fn refresh_pin_chrome(
    pin: &mut PinnedPreview,
    now: Instant,
    cursor: Option<(i32, i32)>,
) -> bool {
    // Update `POINTER_NEAR_PIN` from the tick's cursor and `PIN_WINDOW_BOX` (the same box the wheel
    // hook reads in `note_the_pointer_near_a_pin`, so hook and tick agree). `the_pin_asks_the_pointer`
    // reads it to keep the short pinned cadence while a hand is near and sleep when none is.
    set_pointer_near_the_pin(
        !pin.collapsed
            && crate::app::seam::PIN_WINDOW_BOX
                .get()
                .zip(cursor)
                .is_some_and(|(window, point)| pointer_is_near_the_pin_box(window, point)),
    );

    // ORDER: refresh the volume popup before the strips — a popup it closes must not keep holding the
    // transport bar up in the `bar` expression below. Runs for every kind and before the collapsed
    // return; the panel hangs off the transport's Volume button or the sound card's volume button
    // (`pinned_volume_panel`), not only off a strip.
    let closed = refresh_pin_volume(pin, cursor);

    // Publish the wheel-hook volume region (button + open panel) from the tick: the hook cannot take
    // `PIN_STATE`; the hook checks `PIN_VOLUME_REGION` before `PIN_ZOOM_REGION`
    // (`src/shell/wheel_input.rs::wheel_hook_proc`).
    publish_pin_volume_region(Some(pin));
    // Publish the FPS-control region on the same clock; the hook checks `PIN_FPS_REGION` before the
    // picture zoom box so a notch over the pace panel is never the zoom's.
    publish_pin_fps_region(Some(pin));

    // Card menu: row under the hand, flyout hover timer and whether an open flyout is still wanted
    // (`src/ui/preview_window/pin_menu.rs::refresh_pin_menu`); returns false immediately when
    // `!pin.menu.open`, so it is cheap on every kind.
    let menu = refresh_pin_menu(pin, now, cursor);

    // Collapsed: pin window hidden behind the bubble, no caption strip or caption buttons. Clear the
    // caption tooltip (`refresh(None, now)`) and return only popup/menu/tooltip changes; strip, card,
    // playlist and find polls do not run for a bubble.
    if pin.collapsed {
        return closed || menu || pin.tooltip.refresh(None, now);
    }

    // Pointer-asked strips exist only when `pin.hides_chrome` (overlay kinds: chrome drawn over the
    // media). Band kinds (`!hides_chrome`: Text/Archive/Peazip/full Pdf/Audio/None, plus
    // EngineSvg/EngineFont with page running) carry `PinChrome::always` and are not touched here
    // (`pin_hides_chrome`, `pin_overlay_chrome`).
    let mut shown = false;
    if pin.hides_chrome {
        // Hosted-film handover (`pin_chrome_is_held_down` -> `pin_handover_armed`) forces both strips
        // off: the pinned player is waiting for its first frame and the pin window is not on screen
        // yet; a handover is not an arrival, only the pointer asks strips back
        // (`src/ui/preview_window/pin_film_host.rs::settle_pin_handover`).
        //
        // `film_window_without_a_picture`: hosted player has its window up
        // (`the_hosted_player_is_drawing`) but no proved frame (`!the_hosted_frame_is_up`). GOTCHA: a
        // file step's incoming player is in this state while its frame is not proved; a step is not an
        // arrival, so the arrival branch waits for the frame while the pointer branch keeps an
        // already-shown strip up (see below).
        let pid = VIDEO_PID.load(Ordering::SeqCst);
        let film_window_without_a_picture = pin_film_host::the_hosted_player_is_drawing(pid)
            && !pin_film_host::the_hosted_frame_is_up(pid);
        let (caption, bar) = if pin_chrome_is_held_down() {
            (false, false)
        } else {
            // Arrival window is one-shot: clear `until` once `now >= until`; afterwards only the
            // pointer asks strips (`PinChrome::on_arrival` is the only setter).
            if pin.chrome.until.is_some_and(|until| now >= until) {
                pin.chrome.until = None;
            }

            match pin.chrome.until.is_some() {
                true if film_window_without_a_picture => (false, false),
                true => (true, true),
                false => {
                    let (caption, bar) = pin_chrome_near(pin, cursor);
                    // `pin_chrome_near` is geometric only; a window standing over the pin is near
                    // without hovering it, so hide both strips when occluded (`pin_chrome_occluded`).
                    let (caption, bar) = if (caption || bar) && pin_chrome_occluded(pin, cursor) {
                        (false, false)
                    } else {
                        (caption, bar)
                    };
                    // While `film_window_without_a_picture`, intersect with previous state: a strip
                    // that is down stays down (`PinChrome::hidden`), an up strip stays only if still
                    // asked (`caption && pin.chrome.caption`) — no blink under a resting hand.
                    if film_window_without_a_picture {
                        (caption && pin.chrome.caption, bar && pin.chrome.bar)
                    } else {
                        (caption, bar)
                    }
                }
            }
        };

        // Transport bar stays up while its Volume or Fps popup is open (`TransportPart::Volume`,
        // `TransportPart::Fps`): hiding the bar would hide the button that opened the popup. Gated by
        // `pin.transport_bar` so a sound card's popup (button on the card, no strip) cannot force a
        // nonexistent bar on.
        let bar = pin.transport_bar && (bar || pin.volume.open || pin.fps.open);

        shown = (pin.chrome.caption, pin.chrome.bar) != (caption, bar);
        pin.chrome.caption = caption;
        pin.chrome.bar = bar;
    }

    // Sound card hover (controls, window buttons, facts line): asked here and on
    // `src/ui/preview_window/pin_input.rs::pinned_mouse_move`; the tick is what notices the pointer
    // leaving, since no more moves arrive. Runs for every kind (outside `hides_chrome`): a card is a
    // media frame with no pointer-asked/arrival chrome (`pin_audio_hover_refresh`).
    let card = pin_audio_hover_refresh(pin, cursor);

    // Playlist band row hover (same tick reason: a departed pointer sends no moves); asks the window
    // the pointer is in for the row, not the pin's laid-out box
    // (`src/ui/preview_window/pin_playlist.rs::pin_playlist_hover_refresh`).
    let playlist =
        pin_playlist::pin_playlist_hover_refresh(pin, pin_lifecycle::pinned_window(), cursor);

    // Caption tooltip: `pin.hovered` (caption button, written only by moves this window receives)
    // ANDed with `cursor` still inside the caption band, so a departed pointer (which sends no more
    // moves) clears the name; written-line part from `caption_text_tooltip_target` (cursor). Runs on
    // every kind (caption exists for all; tooltip layout hangs below the strip over the media band —
    // `src/text/pin_chrome/bubble.rs::tooltip_layout`), and every tick: all polls below are evaluated
    // unconditionally before the OR return (no short-circuit).
    let spoken = cursor
        .filter(|(x, y)| {
            let window = pin.window_box();
            let band = pin.caption;
            *x >= window.0 && *x < window.2 && *y >= window.1 && *y < window.1 + band
        })
        .and(pin.hovered);
    let text_spoken = caption_text_tooltip_target(pin, cursor);
    let spoken = pin.tooltip.refresh_with_text(spoken, text_spoken, now);

    // Find-bar card over a pinned page: same tick poll (a departed pointer sends no moves). Asked of
    // the pin in hand via `src/ui/preview_window/text_find.rs::hover_over(pin, local_x, local_y)`;
    // outside the window box passes `(-1, -1)` to clear the hover. `text_find::hover` re-locks
    // `PIN_STATE`, so it is not used here.
    let window = pin.window_box();
    let find = cursor
        .filter(|(x, y)| *x >= window.0 && *x < window.2 && *y >= window.1 && *y < window.3)
        .map(|(x, y)| text_find::hover_over(pin, x - window.0, y - window.1))
        .unwrap_or_else(|| text_find::hover_over(pin, -1, -1));

    spoken || shown || closed || card || playlist || menu || find
}

/// Caption text part whose tooltip the pointer at `cursor` asks for, or `None`.
/// CONTRACT: `None` when no cursor, collapsed, `pin.caption <= 0`, `!pin.chrome.caption`, pointer
/// outside `window.1..window.1 + pin.caption`, or
/// `!pin_chrome::caption_fits(width, pin.dpi, pin.frame != PinFrame::None)` (false when width <= 0).
/// Otherwise `CaptionTextLayout::tooltip_part_at(local_x, local_y)` (`src/text/pin_chrome/caption.rs`):
/// - `Detail` on the detail or separator run;
/// - `Filename` on the title run only when `!detail_complete` (facts cut or omitted);
/// - `Filename` in the empty title room `0..name_right` when both runs are absent and `line_present`
///   (caption narrowed past its name).
///
/// `caption_tooltip_text`: `Detail` -> facts string; `Filename` -> name + separator + facts.
fn caption_text_tooltip_target(
    pin: &PinnedPreview,
    cursor: Option<(i32, i32)>,
) -> Option<pin_chrome::CaptionTextPart> {
    let (x, y) = cursor?;
    if pin.collapsed || pin.caption <= 0 || !pin.chrome.caption {
        return None;
    }
    let window = pin.window_box();
    if !(x >= window.0 && x < window.2 && y >= window.1 && y < window.1 + pin.caption) {
        return None;
    }
    let (width, _) = pin.window_size();
    if !pin_chrome::caption_fits(width, pin.dpi, pin.frame != PinFrame::None) {
        return None;
    }

    let info_mode = current_pin_info_mode();
    let layout = caption_text_layout_for(
        pin,
        info_mode,
        pinned_read_only(),
        full_mode_button_offered(),
    );
    layout.tooltip_part_at(x - window.0, y - window.1)
}

/// Poll the sound card's hover state from screen-space `cursor`; returns true if any state changed
/// (card needs repaint, marks `AUDIO_CARD_DIRTY`).
/// CONTRACT: updates `pin.audio_hovered` (control from `pin_audio_control_at`, filtered by
/// `pin_audio_control_revealed`), `pin.audio_window_buttons` (four window buttons band/span via
/// `pin_audio_window_buttons_at`) and `pin.audio_facts_hovered` (facts line via `pin_audio_facts_at`).
/// Asked both here (tick) and from `src/ui/preview_window/pin_input.rs::pinned_mouse_move` (via
/// `refresh_pin_chrome` and its own copy); the tick is what clears hover after the pointer leaves (no
/// more moves arrive). Non-window controls require the pointer in the card's command-bar band (±16
/// logical px, `pin_audio_control_revealed` -> `pin_audio_command_bar_band`), so artwork hover asks
/// nothing.
pub(super) fn pin_audio_hover_refresh(pin: &mut PinnedPreview, cursor: Option<(i32, i32)>) -> bool {
    let window = pin.window_box();
    let hovered = cursor.and_then(|(x, y)| {
        (x >= window.0 && x < window.2 && y >= window.1 && y < window.3)
            .then(|| pin_audio_control_at(pin, x - window.0, y - window.1))
            .flatten()
            .filter(|control| pin_audio_control_revealed(pin, y - window.1, *control))
    });

    // The card's four window buttons (AlwaysOnTop, Detach, Minimize, Close) show only when the cursor
    // is in both `src/text/audio_preview/page.rs::window_button_band` (top band as tall as the hit
    // boxes) and `window_button_span` (columns from leftmost to rightmost button ± margin) — see
    // `pin_audio_window_buttons_at`; anywhere else hides them again so the name corner shows.
    let shown = cursor.is_some_and(|(x, y)| {
        x >= window.0
            && x < window.2
            && y >= window.1
            && y < window.3
            && pin_audio_window_buttons_at(pin, x - window.0, y - window.1)
    });

    let changed = pin.audio_hovered != hovered || pin.audio_window_buttons != shown;
    pin.audio_hovered = hovered;
    pin.audio_window_buttons = shown;

    // Facts line (not a control): resting on it engages its marquee scroll, leaving winds it home
    // (`pin_audio_facts_at`; read by `src/ui/preview_window/pin_lifecycle.rs::audio_facts_line_engaged`
    // -> `src/text/audio_preview/card.rs::NameScroll::set_engaged` in `event_loop.rs`).
    let on_the_line = cursor.is_some_and(|(x, y)| {
        x >= window.0
            && x < window.2
            && y >= window.1
            && y < window.3
            && pin_audio_facts_at(pin, x - window.0, y - window.1)
    });
    let changed = changed || pin.audio_facts_hovered != on_the_line;
    pin.audio_facts_hovered = on_the_line;

    // Card is a media frame, not chrome: a bare window repaint reuses the cached card (old button
    // wash), so a change must mark `AUDIO_CARD_DIRTY` (drained by the loop's audio arm and by
    // `pin_chrome_owes_a_repaint` for non-Audio pins).
    if changed {
        AUDIO_CARD_DIRTY.store(true, Ordering::Release);
    }

    changed
}

/// Poll whether the volume popup is still wanted; returns true only if it was open and is now closed
/// (repaint owed).
/// CONTRACT: false with no change when `!pin.volume.open || pin.volume.dragging` (a held knob keeps
/// the popup whatever the pointer does) or when `pinned_volume_panel`/`pinned_volume_button` is
/// `None`. Otherwise keeps it open while cursor is in the button rect, in the panel rect expanded by
/// `logical_px(dpi, PIN_CHROME_NEAR_PIXELS).max(1)`, or in either `pin_chrome_near` band; otherwise
/// sets `pin.volume.open = false` and returns true.
pub(super) fn refresh_pin_volume(pin: &mut PinnedPreview, cursor: Option<(i32, i32)>) -> bool {
    if !pin.volume.open || pin.volume.dragging {
        return false;
    }

    // Ask `pinned_volume_panel(pin)` of the pin in hand, not the installed pin: the tick must measure
    // the window under the hand or the popup closes while the pointer is still on it.
    let Some(popup) = pinned_volume_panel(pin) else {
        return false;
    };
    let Some(button) = pinned_volume_button(pin) else {
        return false;
    };

    let margin = logical_px(pin.dpi, PIN_CHROME_NEAR_PIXELS).max(1);
    let window = pin.window_box();
    let on_the_popup = cursor.is_some_and(|(x, y)| {
        let (x, y) = (x - window.0, y - window.1);
        // Button rect is tested exactly, while the panel is expanded by `margin`: a wheel notch on the
        // button opens the panel (`src/ui/preview_window/pin_input.rs::open_pin_volume`) and must not
        // be closed on the next tick.
        (x >= button.left && x < button.right && y >= button.top && y < button.bottom)
            || (x >= popup.panel.left - margin
                && x < popup.panel.right + margin
                && y >= popup.panel.top - margin
                && y < popup.panel.bottom + margin)
    });

    let (near_caption, near_bar) = pin_chrome_near(pin, cursor);
    if on_the_popup || near_caption || near_bar {
        return false;
    }

    pin.volume.open = false;
    true
}

/// Geometric pointer-near test for the two chrome strips; returns `(near_caption, near_bar)`.
/// CONTRACT: `None` cursor -> `(false, false)`. `margin = logical_px(dpi, PIN_CHROME_NEAR_PIXELS).max(1)`;
/// `None` if `x < window.0 - margin || x > window.2 + margin`.
/// `at_the_top`: `y` in `[window.1 - margin, window.1 + caption + margin]` (`caption = pin.caption`).
/// `at_the_bottom`: `transport > 0 && y` in `[window.3 - transport - margin, window.3 + margin]`
/// (`transport = pinned_transport_height(dpi, pin.transport_bar)`).
/// Geometric only: occlusion/hover is checked by `pin_chrome_occluded` where strips are decided;
/// strip selection calls this only under `pin.hides_chrome`, while `refresh_pin_volume` uses both
/// bands to keep the popup open.
pub(super) fn pin_chrome_near(pin: &PinnedPreview, cursor: Option<(i32, i32)>) -> (bool, bool) {
    let Some((x, y)) = cursor else {
        return (false, false);
    };

    let window = pin.window_box();
    let margin = logical_px(pin.dpi, PIN_CHROME_NEAR_PIXELS).max(1);
    if x < window.0 - margin || x > window.2 + margin {
        return (false, false);
    }

    let caption = pin.caption;
    let transport = pinned_transport_height(pin.dpi, pin.transport_bar);

    // `caption = pin.caption` (`pinned_caption_height`; 0 for Audio, so `at_the_top` is then just the
    // margin band around `window.1`). `transport = pinned_transport_height(dpi, pin.transport_bar)`;
    // 0 -> `at_the_bottom` always false.
    let at_the_top = y >= window.1 - margin && y <= window.1 + caption + margin;
    let at_the_bottom =
        transport > 0 && y >= window.3 - transport - margin && y <= window.3 + margin;

    (at_the_top, at_the_bottom)
}

/// Pointer-near reach for keeping the loop's short pinned cadence.
/// UNIT: screen px, fixed (not DPI-scaled); 48 = 2 * `PIN_CHROME_NEAR_PIXELS` (24 logical), covering
/// the chrome reach up to 200% display scaling and wider than needed at 100%.
pub(super) const POINTER_NEAR_PIN_PIXELS: i32 = 48;

/// Whether `point` is near `window`'s top/bottom chrome bands (loop cadence + hook wake; looser than
/// `pin_chrome_near`, fixed 48 px margin).
/// CONTRACT: `across = x in [window.0 - 48, window.2 + 48]`; top band `y in [window.1 - 48,
/// window.1 + 96]`; bottom band `y in [window.3 - 96, window.3 + 48]`; middle of the window false.
pub(super) fn pointer_is_near_the_pin_box(window: ScreenRegion, point: (i32, i32)) -> bool {
    let (x, y) = point;
    let margin = POINTER_NEAR_PIN_PIXELS;
    let across = x >= window.0 - margin && x <= window.2 + margin;
    let at_the_top = y >= window.1 - margin && y <= window.1 + 2 * margin;
    let at_the_bottom = y >= window.3 - 2 * margin && y <= window.3 + margin;

    across && (at_the_top || at_the_bottom)
}

/// Whether the pointer was last seen near the standing pin's window. Written by the wheel hook
/// (`note_the_pointer_near_a_pin`, AcqRel swap) and the tick (`set_pointer_near_the_pin`, Release);
/// read Acquire by `pointer_is_near_the_pin` / `the_pin_asks_the_pointer`.
static POINTER_NEAR_PIN: AtomicBool = AtomicBool::new(false);

/// Whether the pointer is near the standing pin (`POINTER_NEAR_PIN`, Acquire), as last written by
/// the wheel hook or the tick.
pub(super) fn pointer_is_near_the_pin() -> bool {
    POINTER_NEAR_PIN.load(Ordering::Acquire)
}

/// Record whether `point` is near the standing pin's window; wakes the preview loop only when the
/// answer changed (`POINTER_NEAR_PIN.swap`, `wake_preview_loop`).
/// Called from the low-level mouse hook on every `WM_MOUSEMOVE` (`src/shell/wheel_input.rs`): the
/// hook sees the pointer outside any of this app's windows, so a hand approaching a hidden caption
/// edge wakes a sleeping loop before entering the window (fixed 48 px band,
/// `pointer_is_near_the_pin_box`; the chrome itself asks within `PIN_CHROME_NEAR_PIXELS` logical px).
/// Unchanged moves cost one comparison and no wake.
pub(crate) fn note_the_pointer_near_a_pin(point: (i32, i32)) {
    let near = pinned()
        && crate::app::seam::PIN_WINDOW_BOX
            .get()
            .is_some_and(|window| pointer_is_near_the_pin_box(window, point));

    if POINTER_NEAR_PIN.swap(near, Ordering::AcqRel) != near {
        crate::app::seam::wake_preview_loop();
    }
}

/// Store the near answer from the tick/move (`refresh_pin_chrome`) without waking: the loop is
/// already awake and asking. Release store; the hook path uses `note_the_pointer_near_a_pin`.
pub(super) fn set_pointer_near_the_pin(near: bool) {
    POINTER_NEAR_PIN.store(near, Ordering::Release);
}

/// Whether a standing pin keeps the short pinned cadence (`STATIC_PIN_WAIT_MS`, 50 ms) instead of
/// sleeping until a message/wake (`STATIC_PIN_IDLE_WAIT_MS`, 1500 ms;
/// `src/ui/preview_window/tick.rs::the_wait_a_tick_takes`).
/// CONTRACT: `false` when `!pinned()`. True when any of:
/// - `pin_window::pin_claims_the_keyboard() && !pin_is_focused()`;
/// - `text_find::is_open()`, `text_caret::a_caret_is_blinking()`, `pin_playlist::search_has_focus()`;
/// - `!pin.collapsed && pointer_is_near_the_pin()`;
/// - `a_pin_asks_the_pointer(pin)` (drag, arrival `until`, visible hiding strips, caption hover/press,
///   volume/fps/menu open, tooltip asking, card hover/press/window-buttons/facts).
///
/// Falls back to `pointer_is_near_the_pin()` when `pinned()` is true but `pin_state()`/`pin()` is
/// absent (poisoned lock).
/// WHY: an idle pinned picture has none of these true, so its loop sleeps at the long idle ceiling
/// (~2 ticks per 3 s).
pub(super) fn the_pin_asks_the_pointer() -> bool {
    if !pinned() {
        return false;
    }
    if super::pin_window::pin_claims_the_keyboard() && !pin_is_focused() {
        return true;
    }
    if text_find::is_open() || text_caret::a_caret_is_blinking() || pin_playlist::search_has_focus()
    {
        return true;
    }

    let Some(pinned) = pin_state() else {
        return pointer_is_near_the_pin();
    };
    let Some(pin) = pinned.pin() else {
        return pointer_is_near_the_pin();
    };
    // Collapsed bubble is its own window; the pin's hidden window box must not keep the short
    // cadence via `pointer_is_near_the_pin` (`refresh_pin_chrome` stores near=false when collapsed).
    if !pin.collapsed && pointer_is_near_the_pin() {
        return true;
    }

    a_pin_asks_the_pointer(pin)
}

/// Whether `pin`'s own state has something the pointer or a clock is asked about (see
/// `the_pin_asks_the_pointer`); a collapsed pin checks only `menu.open` / `tooltip.is_asking()`.
pub(super) fn a_pin_asks_the_pointer(pin: &PinnedPreview) -> bool {
    if pin.collapsed {
        // Collapsed bubble: its own window answers its own presses, no pointer-asked chrome; only an
        // open menu panel or an asking tooltip keeps the clock.
        return pin.menu.open || pin.tooltip.is_asking();
    }

    pin.dragging.is_some()
        || pin.chrome.until.is_some()
        || (pin.hides_chrome && (pin.chrome.caption || pin.chrome.bar))
        || pin.hovered.is_some()
        || pin.pressed.is_some()
        || pin.volume.open
        || pin.fps.open
        || pin.menu.open
        || pin.tooltip.is_asking()
        || pin.audio_hovered.is_some()
        || pin.audio_pressed.is_some()
        || pin.audio_window_buttons
        || pin.audio_facts_hovered
}

/// Whether a window other than the pin's own stands over the pin at `cursor` (see
/// `refresh_pin_chrome`): a hand over Notepad standing over the pin is not asking for the pin's
/// caption.
///
/// CONTRACT: `false` when `cursor` is `None`, outside `pin.window_box()`, or there is no
/// `real_pin_window` / the stored handle no longer names a window; the desktop margin
/// `pin_chrome_near` reaches (`PIN_CHROME_NEAR_PIXELS` past the edge) is never occluded, so a hand
/// one pixel above the caption still gets it. Otherwise `under = window_at_point(x, y)` is
/// occluded iff `under != hwnd` and `!a_window_of_the_pins_own(under)` (traced when occluded).
///
/// WHY the window under the point rather than z-order: the strips are disabled children
/// (`pin_chrome_strips`), skipped by `WindowFromPoint`, so over the pin's own chrome the pin window
/// comes back.
///
/// A window of the pin's film counts as the pin, not as a cover: the film host
/// (`pin_film_host::film_host`), a player window this app began (`engine_processes::holds_a_player`)
/// — the incoming player or the outgoing one kept until its replacement draws, so the one pid the
/// host names is not enough — and any window of this app's own process or its player
/// (`pin_lifecycle::pid_is_the_previews`, e.g. the taskbar stand-in worn with `Always On Top` off).
/// See `a_window_of_the_pins_own`.
fn pin_chrome_occluded(pin: &PinnedPreview, cursor: Option<(i32, i32)>) -> bool {
    let Some((x, y)) = cursor else {
        return false;
    };
    let window = pin.window_box();
    if x < window.0 || x >= window.2 || y < window.1 || y >= window.3 {
        return false;
    }
    let Some(hwnd) = pin_real_window::real_pin_window() else {
        return false;
    };
    // INVARIANT: a stale `REAL_PIN_HWND` (a destroyed pin window left in the slot by a panic,
    // or a window the Shell took away) cannot be under `WindowFromPoint`, so asking would report
    // the foreign window at the point as standing over the pin and hide its chrome (`bf3-d`
    // #10-#13). A handle that no longer names a window is no pin to occlude: false, like None.
    // SAFETY: `IsWindow` only reads whether the handle is a live window.
    if !unsafe { IsWindow(hwnd).as_bool() } {
        return false;
    }
    let under = window_at_point(x, y);
    let occluded = under != hwnd.0 as isize && !a_window_of_the_pins_own(under);
    if occluded {
        note_pin_trace!(
            "chrome occluded by {:?} over the pin {:?}: the strips the pointer asked for go down",
            HWND(under as *mut _),
            hwnd,
        );
    }
    occluded
}

/// Whether `under` (`WindowFromPoint`'s answer) is the pin's own rather than somebody else's (see
/// `pin_chrome_occluded`).
///
/// CONTRACT: `true` for `0` (no window in open space), the pin window or any of its children
/// (`GetAncestor(GA_ROOT) == real_pin_window`), `pin_film_host::film_host`, and any window whose
/// pid is this app (`pin_lifecycle::pid_is_the_previews`), a player this app recorded
/// (`engine_processes::holds_a_player`), or the host's player (`hosted_player_pid`). Any other
/// process's window -> `false`.
fn a_window_of_the_pins_own(under: isize) -> bool {
    // CONTRACT: no window under the point is nothing standing over the pin; treating 0 as somebody
    // else's would hide a strip from a pointer near the pin in open space.
    if under == 0 {
        return true;
    }

    // The pin's own children are the pin: a strip `WindowFromPoint` does return is the chrome the
    // pointer asked for, not a cover.
    if pin_real_window::real_pin_window()
        .is_some_and(|pin| unsafe { GetAncestor(HWND(under as *mut _), GA_ROOT) == pin })
    {
        return true;
    }

    if pin_film_host::film_host().is_some_and(|host| host.0 as isize == under) {
        return true;
    }
    let mut owner = 0;
    unsafe { GetWindowThreadProcessId(HWND(under as *mut _), Some(&mut owner)) };
    pin_lifecycle::pid_is_the_previews(owner)
        || engine_processes::holds_a_player(owner)
        || pin_film_host::hosted_player_pid() == Some(owner)
}

/// Window under screen point (x, y). Tests stand an answer in (`stand_window_at_point_in`): a
/// headless run has no pointer and the desktop has no pin (see `pin_chrome_occluded`).
fn window_at_point(x: i32, y: i32) -> isize {
    #[cfg(test)]
    if let Ok(held) = WINDOW_AT_POINT_STAND_IN.lock() {
        if let Some(answer) = *held {
            return answer;
        }
    }

    use windows::Win32::UI::WindowsAndMessaging::WindowFromPoint;
    unsafe { WindowFromPoint(POINT { x, y }) }.0 as isize
}

/// Stand `window_at_point`'s answer for a test, or restore the desktop's with `None`.
#[cfg(test)]
pub(super) fn stand_window_at_point_in(answer: Option<isize>) {
    if let Ok(mut held) = WINDOW_AT_POINT_STAND_IN.lock() {
        *held = answer;
    }
}

/// Test stand-in read by `window_at_point` (`Some` overrides the desktop; see
/// `stand_window_at_point_in`).
#[cfg(test)]
static WINDOW_AT_POINT_STAND_IN: Mutex<Option<isize>> = Mutex::new(None);

/// Whether the pin's caption and transport strips are painted *over* the media rather than in
/// bands above and below it (`PinnedPreview::overlay`; `pin_hides_chrome` returns the same answer for
/// `PinnedPreview::hides_chrome`).
///
/// CONTRACT:
/// - `EngineSvg` / `EngineFont`: overlay iff `!page_runs`. A running page
///   (`webview_preview::page_runs`; `src/engines/webview_preview/host.rs::put_window`) is a normal
///   window in front of the pin, so a strip painted over it sits underneath; a non-running page is
///   a source window the pin samples through the Shell thumbnail (`pin_page_thumbnail`) and paints
///   over.
/// - Any other non-engine kind: overlay iff `pin_frame(Some(kind), document_is_full) ==
///   PinFrame::Shaped` — the window box is then the media box, so strips lie inside the picture, not
///   in empty bands. `Free` kinds (`Text`, `Archive`, `Peazip`, Full-Mode `Pdf` Chromium viewer)
///   and `Audio` (`PinFrame::None` card) -> `false`; Preview-Mode `Pdf` is `Shaped` (this app's
///   raster page) -> `true`; every other kind (`_ => Shaped`) -> `true`.
/// - `None` -> `false`.
///
/// `page_runs` is meaningful only for the two browser kinds
/// (`src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts` passes `false` for all
/// others). Collapse to the bubble is not part of this answer (`pin_hides_chrome` consumers check
/// `collapsed`). An FFmpeg player window is covered by the `Shaped` rule: the pin's own window is on
/// top while any strip shows and the player's raise is held off (`pin_chrome_up`).
pub(super) fn pin_overlay_chrome(
    kind: Option<MediaType>,
    page_runs: bool,
    document_is_full: bool,
) -> bool {
    match kind {
        Some(MediaType::EngineSvg) | Some(MediaType::EngineFont) => !page_runs,
        Some(kind) => {
            !kind.is_engine() && pin_frame(Some(kind), document_is_full) == PinFrame::Shaped
        }
        None => false,
    }
}

/// Seek requested by a press on a pinned sound's card bar: `Some(seconds)`, answered on the preview
/// loop's next tick by `settle_pinned_audio_seek`.
/// WHY deferred: the card clock and the app's sound player belong to the loop; window proc only
/// stores the request (`pin_input.rs::pinned_audio_control_press`) and marks `AUDIO_CARD_DIRTY`.
pub(super) static PIN_AUDIO_SEEK: Lazy<Mutex<Option<f64>>> = Lazy::new(|| Mutex::new(None));

/// Play/pause requested by a click on a pinned sound's card (`ask_pin_audio_toggle`); drained on the
/// preview loop's next tick by `settle_pinned_audio_toggle`.
/// WHY deferred: the card clock and the player are the loop's (`toggle_pinned_audio`).
pub(super) static PIN_AUDIO_TOGGLE: AtomicBool = AtomicBool::new(false);

/// Ask for a pinned sound to be held/resumed from the card's play button; sets `PIN_AUDIO_TOGGLE`.
pub(super) fn ask_pin_audio_toggle() {
    PIN_AUDIO_TOGGLE.store(true, Ordering::Release);
}

/// Drain `PIN_AUDIO_TOGGLE` and toggle the pinned sound (`toggle_pinned_audio`).
/// ORDER: runs on the preview loop tick right after `settle_pinned_audio_seek` and before the
/// collapse handling (`event_loop.rs`); it owns the loop-local audio clock (`audio_started` /
/// `offset` / `paused`) and the player, which the window proc must not touch.
pub(super) fn settle_pinned_audio_toggle(
    started: &mut Option<Instant>,
    offset: &mut f64,
    paused: &mut Option<f64>,
) {
    if !PIN_AUDIO_TOGGLE.swap(false, Ordering::AcqRel) {
        return;
    }

    toggle_pinned_audio(started, offset, paused);
}

/// Transport state after a seek on a pinned sound: `(started, offset, paused)`.
/// CONTRACT:
/// - was playing: clock restarts at `seconds`, no hold; `player_came_up == false` leaves
///   `started = None` (no clock rather than a hold over a sound nothing is playing);
/// - was held (`!was_playing`): the hold moves to `seconds` (`(None, seconds, Some(seconds))`) — a
///   seek never starts a sound the user is not listening to; the next key begins the player there.
///
/// INVARIANT: a hold (`paused.is_some()`) is never returned for a sound a player is playing.
pub(super) fn pinned_audio_after_seek(
    was_playing: bool,
    player_came_up: bool,
    seconds: f64,
) -> (Option<Instant>, f64, Option<f64>) {
    if !was_playing {
        return (None, seconds, Some(seconds));
    }

    (player_came_up.then(Instant::now), seconds, None)
}

/// Apply a requested seek (`PIN_AUDIO_SEEK`) to the pinned sound on the loop tick.
/// - Native engine: `video_player::seek(seconds)`; the engine seeks itself and the card clock reads
///   it, so nothing is recorded.
/// - FFmpeg (`Player::Ffmpeg`): if playing, `restart_pinned_audio(path, seconds)` (a new player
///   begun at that second; see `restart_pinned_audio`); if held, no restart and
///   `pinned_audio_after_seek` moves the hold.
/// - No request / no pinned media / unplayable track: no-op (card not marked).
///
/// ORDER/CONTRACT: marks `AUDIO_CARD_DIRTY` so the card repaints at the sought second this tick;
/// runs before the collapse block in `event_loop.rs` so a held sound parks at the new second.
pub(super) fn settle_pinned_audio_seek(
    started: &mut Option<Instant>,
    offset: &mut f64,
    paused: &mut Option<f64>,
) {
    let seconds = {
        let Ok(mut request) = PIN_AUDIO_SEEK.lock() else {
            return;
        };
        let Some(seconds) = request.take() else {
            return;
        };
        seconds
    };

    let Some((path, _)) = pinned_media_owner() else {
        return;
    };

    // GOTCHA: which player plays the file is asked of `playing_player`, not `track.player`
    // (normalization can force ffplay).
    let Some(track) = audio_track::playable(&path) else {
        return;
    };

    match playing_player(&path, &track) {
        Player::Native => video_player::seek(seconds),
        Player::Ffmpeg => {
            let was_playing = paused.is_none();
            let player = was_playing
                .then(|| restart_pinned_audio(&path, seconds))
                .flatten();

            (*started, *offset, *paused) =
                pinned_audio_after_seek(was_playing, player.is_some(), seconds);
        }
    }

    // Card must redraw at the sought second now (see `AUDIO_CARD_DIRTY`).
    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
}

/// Tell mpv (the pin's running video player) `level` over its IPC pipe; if the write landed, move
/// `audio_guard`'s record (`audio_guard::the_level_moved`) to match and return `true`.
///
/// CONTRACT: called only on the mpv road (`flush_pin_volume_level`, `settle_pin_volume`'s mpv arm);
/// `mpv_ipc::set_volume` itself must not call `the_level_moved` (`tick` calls it holding the guard
/// lock; see `audio_guard::the_level_moved`).
/// INVARIANT: the guard records the last level this app asked mpv for; recording 0 is what stops the
/// guard's level rung re-asserting the launch level over a pin dragged to 0 (the player keeps its
/// track; `mpv_ipc::set_volume` only moves the property). Only a landed write moves it — the same
/// rule as `PinVolume::playing_at`: a level no player was told is still owed to the next one.
fn set_the_pin_players_level(level: u32) -> bool {
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    let told = mpv_ipc::set_volume(pid, level);
    if told {
        audio_guard::the_level_moved(pid, level);
    }
    told
}

/// Level moved by one wheel notch over the pin's volume control.
/// UNIT: percent (5); one `WHEEL_DELTA` (120) notch = `VOLUME_WHEEL_STEP` percent.
pub(super) const VOLUME_WHEEL_STEP: u32 = 5;

/// Ticks of quiet after the last wheel/drag level change before `settle_pin_volume_after_quiet`
/// settles the level: 15 ticks at `FRAME_WAIT_MS` (16 ms) is ~250 ms for the hand to stop turning.
/// UNIT: preview loop ticks.
pub(super) const PIN_VOLUME_SETTLE_TICKS: u32 = 15;

/// Wheel-unit level per percent: `WHEEL_DELTA` (120) / `VOLUME_WHEEL_STEP` (5) = 24.
/// UNIT: wheel units per percent (one notch = 120 units = 5%).
pub(super) const WHEEL_LEVEL_UNITS_PER_PERCENT: i64 = WHEEL_DELTA as i64 / VOLUME_WHEEL_STEP as i64;

/// Wheel-unit pace per frame/s: one whole frame, which is what one wheel notch moves the pace by.
/// UNIT: wheel units per frame/s (`WHEEL_DELTA` = 120); sub-notch travel is kept as a fraction.
pub(super) const WHEEL_FPS_UNITS_PER_FRAME: i64 = WHEEL_DELTA as i64;

/// Add one wheel message's `delta` to a requested pace held in wheel units, clamped to 1..=`max`
/// frames/s (`WHEEL_FPS_UNITS_PER_FRAME` per frame; `max` <= 0 is treated as 1).
/// WHY: a smooth wheel / precision touchpad moves the pace continuously before a whole notch lands.
pub(super) fn fps_after_wheel_delta(units: i64, delta: i32, max: u32) -> i64 {
    let top = i64::from(max.max(1));
    (units + i64::from(delta)).clamp(WHEEL_FPS_UNITS_PER_FRAME, top * WHEEL_FPS_UNITS_PER_FRAME)
}

/// Whole frame/s a wheel-unit request is drawn and played at: rounded to nearest, at least 1.
pub(super) fn fps_from_wheel_units(units: i64) -> u32 {
    let per = WHEEL_FPS_UNITS_PER_FRAME;
    ((units + per / 2) / per).max(1) as u32
}

/// Wheel-unit base a pace notch is added to: `carry` when it still rounds
/// (`fps_from_wheel_units(carry) == pace`), else `pace * WHEEL_FPS_UNITS_PER_FRAME`.
/// `pace` is `PinnedPreview::fps.pace()` (`PinFps::pace`): the wanted/detected pace, or during a
/// glide the rounded applied pace.
/// GOTCHA: unlike `wheel_base_units` there is no `glide_pending` override — a drag or press change
/// in between re-bases the carry so the next notch does not jump the knob back toward the older pace.
pub(super) fn fps_wheel_base_units(carry: Option<i64>, pace: u32) -> i64 {
    let fresh = i64::from(pace) * WHEEL_FPS_UNITS_PER_FRAME;
    match carry {
        Some(units) if fps_from_wheel_units(units) == pace => units,
        _ => fresh,
    }
}

/// Ask the pin's pace to move to `units` (wheel units, `WHEEL_FPS_UNITS_PER_FRAME` per frame/s),
/// clamped to 1..=`current_animated_fps_max()`; the slider is drawn from `pace()` and the applied
/// pace glides there on following ticks (`ramp_pin_fps`).
pub(super) fn set_pin_fps_target(units: i64) {
    let top = i64::from(current_animated_fps_max().max(1));
    let target = units.clamp(WHEEL_FPS_UNITS_PER_FRAME, top * WHEEL_FPS_UNITS_PER_FRAME);
    note_playback_trace!("fps target {}", fps_from_wheel_units(target));
    with_pin(|pin| {
        // ORDER: read `pace()` before setting `target`; the glide starts where the slider is drawn
        // (`PinFps::pace`).
        let shown = i64::from(pin.fps.pace());
        pin.fps.applied = shown * WHEEL_FPS_UNITS_PER_FRAME;
        pin.fps.target = Some(target);
    });
}

/// Step the applied pace one tick toward `PinFps::target` (never past it, never backwards): closes
/// `PIN_VOLUME_RAMP_SHARE` of the gap (at least one fine unit), then writes `PinFps::wanted` and, for
/// animations, `AnimationPlayback::wanted` to the rounded applied pace so the delay scale follows
/// the glide (`AnimationPlayback::delay_scale`; see `effective_frame_delay_ms`). The last tick
/// writes the exact target so a notch settles on a whole frame.
pub(super) fn ramp_pin_fps() {
    let pace = {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        let fps = &mut pin.fps;
        let Some(target) = fps.target else {
            return;
        };

        let gap = target - fps.applied;
        if gap == 0 {
            fps.target = None;
            return;
        }

        // At least 1 fine unit while a gap remains; a small gap would round to 0 and stick.
        let share = (gap as f32 * PIN_VOLUME_RAMP_SHARE).round() as i64;
        let step = share.abs().max(1) * gap.signum();
        let applied = fps.applied + step;
        let landed = applied == target;
        let applied = if landed { target } else { applied };
        fps.applied = applied;
        // INVARIANT: `wanted` follows the glide each tick so the landed pace stays after `target`
        // clears.
        fps.wanted = Some(fps_from_wheel_units(applied));
        if landed {
            fps.target = None;
        }
        fps_from_wheel_units(applied)
    };

    // The animation plays at the pace the slider has got to (delay scale reads `wanted`); writing it
    // only at the end would jump the picture when the knob stops (`AnimationPlayback::delay_scale`).
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(media) = media.as_mut() {
            if media.media_type.is_animation() {
                media.animation.wanted = Some(pace);
            }
        }
    }
}

/// Whether the pace is still moving: a wheel notch not yet drained (`pin_fps_delta_pending`) or a
/// glide target pending (`PinFps::target`). Keeps the loop at `FRAME_WAIT_MS` (16 ms) rather than
/// the pinned static wait (`STATIC_PIN_WAIT_MS`, 50 ms) while the wheel turns the pace (see
/// `pin_volume_is_moving`, `wait_before_the_next_tick`).
pub(super) fn pin_fps_is_moving() -> bool {
    if crate::app::seam::pin_fps_delta_pending() {
        return true;
    }

    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.fps.target.is_some()))
        .unwrap_or(false)
}

/// Add one wheel message's `delta` to a level held in wheel units, clamped to 0..=100 percent
/// (`WHEEL_LEVEL_UNITS_PER_PERCENT` per percent). Units are exact: no per-message rounding/drop.
pub(super) fn volume_after_wheel_delta(level_units: i64, delta: i32) -> i64 {
    (level_units + i64::from(delta)).clamp(0, 100 * WHEEL_LEVEL_UNITS_PER_PERCENT)
}

/// Whole percent a wheel-unit level is drawn and played at: rounded to nearest, clamped 0..=100.
pub(super) fn volume_from_wheel_units(level_units: i64) -> u32 {
    let per = WHEEL_LEVEL_UNITS_PER_PERCENT;
    ((level_units + per / 2) / per).clamp(0, 100) as u32
}

/// Wheel-unit base a volume notch is added to: `carry` when `glide_pending` or when `carry` still
/// rounds (`volume_from_wheel_units(carry) == level`), else `level * WHEEL_LEVEL_UNITS_PER_PERCENT`.
/// `carry` is a full level in wheel units (sub-notch fraction kept), not relative travel.
/// GOTCHA: a drag/tray row/key moves `level` in between; re-basing on `fresh` stops the next notch
/// jumping the thumb back toward the older level. A glide in flight keeps the carry whole — it is
/// where the wheel is going, not a level passed through (`ramp_pin_volume`, `pin_volume_target_pending`).
pub(super) fn wheel_base_units(carry: Option<i64>, level: u32, glide_pending: bool) -> i64 {
    let fresh = i64::from(level) * WHEEL_LEVEL_UNITS_PER_PERCENT;
    match carry {
        Some(units) if glide_pending || volume_from_wheel_units(units) == level => units,
        _ => fresh,
    }
}

/// Set the pin's level to `level` (clamped 0..=100) from a drag, tray row, key or wheel-less
/// control.
///
/// - Records the media kind (`PinVolume::audio`) so the pin keeps this level only for files of that
///   kind (`pinned_level`).
/// - Drops any wheel glide (`target = None`, `applied` re-based) — a level in hand is heard at once.
/// - `pending |= pin_level_is_immediate()`: a live-take player (media engine, mpv, or a running
///   ffplay's mixer session) gets the level coalesced on the next tick (`flush_pin_volume_level`);
///   with no live road the level waits for `settle_pin_volume`.
/// - `remember_pin_volume(level)` updates the in-memory CONFIG under the `Remember` switch (later
///   players start from it; the file is saved on settle by `save_remembered_pin_volume`).
/// - `quiet = PIN_VOLUME_SETTLE_TICKS` restarts the settle countdown; `AUDIO_CARD_DIRTY` marks the
///   sound card and pin chrome for repaint (`pin_chrome_owes_a_repaint`).
pub(super) fn set_pin_volume(level: u32) {
    let level = level.min(100);
    let audio = matches!(current_media_type(), Some(MediaType::Audio));
    note_playback_trace!("volume set {} audio {}", level, u8::from(audio));
    let immediate = pin_level_is_immediate();
    with_pin(|pin| {
        pin.volume.level = level;
        pin.volume.audio = audio;
        // A drag, tray row or key is a level in hand: no wheel glide is carried on (`ramp_pin_volume`).
        pin.volume.target = None;
        pin.volume.applied = level * WHEEL_LEVEL_UNITS_PER_PERCENT as u32;
        // Coalesced: knob/bar move now, the player hears the latest level once on the next tick
        // (`flush_pin_volume_level`).
        pin.volume.pending |= immediate;
        pin.volume.quiet = PIN_VOLUME_SETTLE_TICKS;
    });

    remember_pin_volume(level);

    // The sound card is a media frame, not chrome: a bare repaint redraws the cached card with the
    // old speaker level, so mark it dirty for the card arm (`AUDIO_CARD_DIRTY`, `event_loop.rs`); a
    // video's level lives in the strip, which repaint does reach.
    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
}

/// Whether the player behind the pin takes a level while it runs, deciding whether a moved level is
/// coalesced into `PinVolume::pending` for the next tick (`flush_pin_volume_level`).
/// CONTRACT: `NativeVideo` and engine-played audio (`audio_preview_level_is_owed_to_the_engine`) ->
/// true; `Audio`/`Video` also true while an ffplay process holds the level (`ffplay_holds_the_level`
/// -> mixer ask); `Video` true for the mpv route (`mpv_takes_a_level_as_it_moves`); else false.
fn pin_level_is_immediate() -> bool {
    match current_media_type() {
        Some(MediaType::NativeVideo) => true,
        Some(MediaType::Audio) => {
            audio_preview_level_is_owed_to_the_engine() || ffplay_holds_the_level()
        }
        Some(MediaType::Video) => mpv_takes_a_level_as_it_moves() || ffplay_holds_the_level(),
        _ => false,
    }
}

/// Share of the remaining gap closed per tick by `ramp_pin_volume` and `ramp_pin_fps`: 0.35 of the
/// gap (at least one fine unit), a glide of a handful of 16 ms ticks per notch.
/// UNIT: fraction of gap, 0..1.
pub(super) const PIN_VOLUME_RAMP_SHARE: f32 = 0.35;

/// Ask the pin's level to move to `units` (wheel units, `WHEEL_LEVEL_UNITS_PER_PERCENT` per percent;
/// clamped 0..=100%): sets `PinVolume::target`, re-bases `applied` on the currently shown `level`,
/// and restarts the quiet countdown. `ramp_pin_volume` glides `level` there on following ticks.
pub(super) fn set_pin_volume_target(units: i64) {
    let target = units.clamp(0, 100 * WHEEL_LEVEL_UNITS_PER_PERCENT) as u32;
    let audio = matches!(current_media_type(), Some(MediaType::Audio));
    note_playback_trace!("volume target {}", target);
    with_pin(|pin| {
        pin.volume.audio = audio;
        pin.volume.target = Some(target);
        pin.volume.applied = pin.volume.level * WHEEL_LEVEL_UNITS_PER_PERCENT as u32;
        // Every notch restarts the quiet countdown so settle waits for the last notch
        // (`settle_pin_volume_after_quiet`).
        pin.volume.quiet = PIN_VOLUME_SETTLE_TICKS;
    });

    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
}

/// Step the applied level one tick toward `PinVolume::target` (never past it, never backwards): a
/// notch is heard as a short ramp rather than a 5% step — `flush_pin_volume_level` tells the player
/// the applied level once a tick and the popup is drawn at it. The last tick writes the exact target
/// so a whole notch lands on precisely `VOLUME_WHEEL_STEP` percent. Sets `pending` when the player
/// takes a live level, remembers the rounded `level`, and marks `AUDIO_CARD_DIRTY`.
pub(super) fn ramp_pin_volume() {
    let per = WHEEL_LEVEL_UNITS_PER_PERCENT;
    // ORDER: no glide target -> nothing to move, so return BEFORE asking the player anything:
    // `pin_level_is_immediate` probes the live player for an Audio pin (`pin_audio_level_road` ->
    // `ffplay_holds_the_level`), and running that on every tick of a standing sound reaped an exited
    // ffplay's handle before `audio_engine::wrap_audio_player` could apply `End of File` (the
    // predicate is side-effect free now too, `ffplay_window::media_player_is_running`).
    let gliding = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.volume.target.is_some()))
        .unwrap_or(false);
    if !gliding {
        return;
    }
    let immediate = pin_level_is_immediate();
    let level = {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        let volume = &mut pin.volume;
        let Some(target) = volume.target else {
            return;
        };

        let gap = i64::from(target) - i64::from(volume.applied);
        if gap == 0 {
            volume.target = None;
            return;
        }

        // At least 1 fine unit while a gap remains; a small gap would round to 0 and stick.
        let share = (gap as f32 * PIN_VOLUME_RAMP_SHARE).round() as i64;
        let step = share.abs().max(1) * gap.signum();
        // Never past the target: the share is under the gap, and the floor above only fires on a gap
        // it cannot overshoot.
        let applied = (i64::from(volume.applied) + step).clamp(0, 100 * per) as u32;
        let before = volume.applied;
        volume.applied = applied;
        let landed = applied == target;
        volume.level = volume_from_wheel_units(if landed {
            i64::from(target)
        } else {
            i64::from(applied)
        });
        if landed {
            volume.target = None;
        }
        // Told to a player that takes a live level each tick of the glide (`flush_pin_volume_level`).
        volume.pending |= immediate;
        (volume.level, applied != before, volume.target)
    };
    let (level, moved, target) = level;
    if moved {
        note_playback_trace!(
            "volume ramp applied {} level {} target {}",
            level,
            level,
            target.map_or_else(|| "none".to_string(), |units| units.to_string())
        );
    }

    remember_pin_volume(level);
    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
}

/// Whether the level is still moving: an undrained wheel notch (`pin_volume_delta_pending`), a glide
/// target, a level still owed (`PinVolume::pending`), or the settle countdown (`quiet > 0`).
/// Keeps the loop at `FRAME_WAIT_MS` (16 ms) while the wheel turns the volume; once settled it drops
/// back to the normal wait (`wait_before_the_next_tick`, `event_loop.rs`).
pub(super) fn pin_volume_is_moving() -> bool {
    if crate::app::seam::pin_volume_delta_pending() {
        return true;
    }

    pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                pin.volume.target.is_some() || pin.volume.pending || pin.volume.quiet > 0
            })
        })
        .unwrap_or(false)
}

/// Whether a pinned preview owes one repaint for its chrome, draining `AUDIO_CARD_DIRTY`: volume
/// changes set that flag for the pin's chrome as well as for a sound card, and only the audio arm
/// repaints a card, so a film's thumb would otherwise wait for an incidental repaint (see
/// `event_loop.rs`).
///
/// CONTRACT: `false` unless `pinned()` and the current kind is not `PreviewType::Audio`; drains via
/// `swap(false)` so many notches in one tick cost one repaint. Audio cards are excluded: their paint
/// is the card, which a bare window repaint cannot redraw.
pub(super) fn pin_chrome_owes_a_repaint() -> bool {
    pinned()
        && current_media_kind() != Some(PreviewType::Audio)
        && AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel)
}

/// Whether a wheel target is still waiting for its glide (`PinVolume::target.is_some()`); read by
/// the loop's wheel arithmetic (`wheel_base_units` keep-whole rule, re-base skip).
pub(super) fn pin_volume_target_pending() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.volume.target.is_some()))
        .unwrap_or(false)
}

/// Tell the current player the latest `PinVolume::level` if `pending`, at most once per preview tick.
/// WHY: a drag/smooth wheel asks on every message; opening a pipe per message made the knob stutter.
/// `level` is updated immediately (popup drawn at it); only the player write waits for the tick.
/// CONTRACT: sets `playing_at` only when a write landed (`told`) and `level` has not moved past
/// `pending` meanwhile; a level not told stays owed to the next player (`settle_pin_volume`).
pub(super) fn flush_pin_volume_level() {
    let pending = {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        if !pin.volume.pending {
            return;
        }
        pin.volume.pending = false;
        pin.volume.level
    };

    let told = match current_media_type() {
        Some(MediaType::NativeVideo) => video_player::set_volume(pending),
        Some(MediaType::Audio) => {
            if audio_preview_level_is_owed_to_the_engine() {
                video_player::set_volume(pending)
            } else if ffplay_holds_the_level() {
                // One-slot last-write-wins ask to the `mixer-level` thread, cheap enough at 60 Hz.
                ask_the_ffplay_its_level(pending);
                true
            } else {
                false
            }
        }
        Some(MediaType::Video) => {
            if mpv_takes_a_level_as_it_moves() {
                set_the_pin_players_level(pending)
            } else if ffplay_holds_the_level() {
                ask_the_ffplay_its_level(pending);
                true
            } else {
                false
            }
        }
        _ => false,
    };
    // Claim moves only where the player was actually told: a claimed level never taken leaves the
    // bar lying and the next player owed nothing (`PinVolume::playing_at`, `settle_pin_volume`).
    if told {
        with_pin(|pin| {
            if pin.volume.level == pending {
                pin.volume.playing_at = pending;
            }
        });
    }
}

/// Whether the pin's current film route is mpv (`VideoRoute::Mpv`) — the one player told a level over
/// its own IPC pipe (`set_the_pin_players_level` -> `mpv_ipc::set_volume`).
/// Asked of the route, not of a player's liveness: the route decides whether the next player can be
/// told live at all; a dead player's failed write falls to `settle_pin_volume`.
fn mpv_takes_a_level_as_it_moves() -> bool {
    pinned_media_owner().is_some_and(|(path, _)| video_route(&path) == VideoRoute::Mpv)
}

/// Write `level` into the in-memory `CONFIG` setting (`audio_volume` / `video_volume`) only when the
/// matching `remember_*_volume` switch is on: a later player starts from it, so an unremembered
/// knob leaves the next file where it was.
/// CONTRACT: no file write here — `save_remembered_pin_volume` saves once on settle
/// (`settle_pin_volume`). Detached window: kept for that window only via
/// `remember_the_detached_pins_level` (`src/app/detach.rs::remember_the_detached_windows_level`).
pub(super) fn remember_pin_volume(level: u32) {
    if crate::app::detach::is_detached() {
        remember_the_detached_pins_level(level);
        return;
    }
    if let Ok(mut config) = CONFIG.lock() {
        match current_media_type() {
            Some(MediaType::Audio) if config.remember_audio_volume => {
                config.audio_volume = level;
            }
            Some(MediaType::NativeVideo) | Some(MediaType::Video)
                if config.remember_video_volume =>
            {
                config.video_volume = level;
            }
            _ => {}
        }
    }
}

/// Save the remembered-level file once the level has settled (knob release or wheel quiet countdown),
/// so a drag is one write instead of one per pointer move.
/// CONTRACT: `put_remembered_pin_volume` brings the in-memory config up to `level` and returns whether
/// the file is owed a save; switch off -> nothing written. Called before the `playing_at == level`
/// early return in `settle_pin_volume`, so a level no player was owed is still saved
/// (`remember_pin_volume`). Detached window never writes the file: remembered in this process only.
pub(super) fn save_remembered_pin_volume(level: u32) {
    // Detached window's level is its own: never written to the setting or the file (leak kept closed).
    if crate::app::detach::is_detached() {
        remember_the_detached_pins_level(level);
        return;
    }
    let Ok(mut config) = CONFIG.lock() else {
        return;
    };
    if put_remembered_pin_volume(&mut config, current_media_type(), level) {
        config.save();
    }
}

/// Record `level` for a detached window's own pin under the current media kind (Audio -> audio slot,
/// Video/NativeVideo -> video slot; see `src/app/detach.rs::remember_the_detached_windows_level`).
/// The window keeps one level per kind; `current_audio_volume` / `current_video_volume` read it via
/// `src/app/detach.rs::detached_volume` in place of the shared settings.
fn remember_the_detached_pins_level(level: u32) {
    match current_media_type() {
        Some(MediaType::Audio) => {
            crate::app::detach::remember_the_detached_windows_level(true, level)
        }
        Some(MediaType::NativeVideo) | Some(MediaType::Video) => {
            crate::app::detach::remember_the_detached_windows_level(false, level)
        }
        _ => {}
    }
}

/// Put `level` into `config`'s `audio_volume` / `video_volume` when the matching `Remember` switch is
/// on; returns whether the file is owed a save (`save_remembered_pin_volume`). Pure over a config in
/// hand so tests can ask without writing a file.
/// GOTCHA: never compare `level` against `config`'s current value — `remember_pin_volume` already
/// wrote every move into the same config, so the comparison is always equal and would skip the save.
pub(super) fn put_remembered_pin_volume(
    config: &mut AppConfig,
    kind: Option<MediaType>,
    level: u32,
) -> bool {
    match kind {
        Some(MediaType::Audio) if config.remember_audio_volume => {
            config.audio_volume = level;
            true
        }
        Some(MediaType::NativeVideo) | Some(MediaType::Video) if config.remember_video_volume => {
            config.video_volume = level;
            true
        }
        _ => false,
    }
}

/// How a moved level on a pinned FFmpeg (non-mpv) video is settled (`pin_level_settled_by`,
/// `settle_pin_volume`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinLevelSettling {
    /// A player is behind the pin (`playing || running`): an ffplay player takes the level at its
    /// mixer session (`ask_the_ffplay_its_level`, gated by `ffplay_holds_the_level`), while any
    /// other `Video` route only updates `playing_at`; nothing is begun/ended/restarted, and
    /// `playing_at` moves to the level.
    Mixed,
    /// A player is behind the pin and holding the file (`held && running`): left as it is, and the
    /// level is owed to the player begun when the file is let go of.
    ///
    /// INVARIANT: `playing_at` is NOT moved, which is what keeps the level owed and makes
    /// `video_key_pause` (`ffplay_window::pinned_level_is_owed_to_the_next_player`) refuse a pause
    /// key until that player has been replaced.
    OwedToTheNextPlayer,
    /// No player behind the pin: nothing is begun; `playing_at` is set to the level, and the next
    /// player is begun at the pin's level.
    Recorded,
}

/// Which settling a moved level gets on a pinned FFmpeg video.
/// ORDER: `held && running` -> `OwedToTheNextPlayer`; else `playing || running` -> `Mixed`; else
/// `Recorded`.
/// - `playing`: `pin_is_playing(&transport)` (a claim that the film is playing; false while held).
/// - `running`: `is_video_process_running()` (a live player process, even one whose handle is lost).
/// - `held`: `transport.paused_at.is_some()`.
///
/// WHY held wins over playing/running: a tune at the mixer of a player holding a frame is not what
/// the user asked for until the film is let go of; `settle_pin_volume` does nothing for it, leaving
/// `playing_at` stale so the level stays owed (`PinLevelSettling::OwedToTheNextPlayer`).
pub(super) fn pin_level_settled_by(playing: bool, running: bool, held: bool) -> PinLevelSettling {
    if held && running {
        PinLevelSettling::OwedToTheNextPlayer
    } else if playing || running {
        PinLevelSettling::Mixed
    } else {
        PinLevelSettling::Recorded
    }
}

/// Settle the pin's current level with the player it is owed to (knob release or wheel quiet
/// countdown, see `settle_pin_volume_after_quiet`).
/// ORDER:
/// 1. Clear `PinVolume::quiet` and `flush_pin_volume_level()` so the latest level is told before
///    `playing_at == level` is checked (a live-told level makes this a no-op below).
/// 2. `save_remembered_pin_volume(level)` runs BEFORE the `playing_at == level` early return, so a
///    remembered level is saved even when no player is owed.
/// 3. By kind: `NativeVideo` -> `video_player::set_volume` (moves `playing_at` only if it landed);
///    `Video` on the mpv route -> `set_the_pin_players_level` (moves `playing_at` only if told; a
///    failed write falls to the arm below); other `Video` -> `pin_level_settled_by(playing, running,
///    held)` (`Mixed`: `ask_the_ffplay_its_level` + `playing_at`; `OwedToTheNextPlayer`: leave
///    `playing_at` standing; `Recorded`: `playing_at = level`); `Audio` -> engine road
///    (`audio_preview_level_is_owed_to_the_engine`): `video_player::set_volume` if a session takes
///    it, else (ffplay sound) set `PIN_AUDIO_VOLUME` for the loop's next tick
///    (`settle_pinned_audio_volume`).
pub(super) fn settle_pin_volume() {
    // Release ends any wheel quiet countdown; flush tells the latest level before asking whether
    // the player already has it.
    with_pin(|pin| pin.volume.quiet = 0);
    flush_pin_volume_level();

    let Some((path, _content, transport, volume)) = pinned_playback_state() else {
        return;
    };
    note_playback_trace!(
        "volume settle level {} playing_at {}",
        volume.level,
        volume.playing_at
    );
    save_remembered_pin_volume(volume.level);
    if volume.playing_at == volume.level {
        return;
    }

    match current_media_type() {
        Some(MediaType::NativeVideo) => {
            // Engine takes a level live; claim moves only if a session took it — a gone session heard
            // nothing, so the level stays owed to the next player (`video_player::set_volume`).
            if video_player::set_volume(volume.level) {
                with_pin(|pin| pin.volume.playing_at = pin.volume.level);
            }
        }
        Some(MediaType::Video)
            if video_route(&path) == VideoRoute::Mpv && set_the_pin_players_level(volume.level) =>
        {
            // mpv was told live as the knob moved (`set_pin_volume`); re-assert. Claim moves only if
            // it landed; a failed write falls through to `pin_level_settled_by` (only a live ffplay
            // mixer takes it there; a dead player records the level).
            with_pin(|pin| pin.volume.playing_at = pin.volume.level);
        }
        Some(MediaType::Video) => match pin_level_settled_by(
            pin_is_playing(&transport),
            is_video_process_running(),
            transport.paused_at.is_some(),
        ) {
            PinLevelSettling::Mixed => {
                ask_the_ffplay_its_level(volume.level);
                with_pin(|pin| pin.volume.playing_at = pin.volume.level);
            }
            PinLevelSettling::OwedToTheNextPlayer => {
                // Nothing done or written: the claim of what the running player was begun at
                // stands, which is what keeps the level owed (`PinVolume::playing_at`,
                // `video_key_pause`).
            }
            PinLevelSettling::Recorded => {
                with_pin(|pin| pin.volume.playing_at = pin.volume.level);
            }
        },
        Some(MediaType::Audio) => {
            let playing = audio_preview_level_is_owed_to_the_engine();
            if playing {
                // Live path usually told the engine already; kept for a level turned before a
                // session existed (`set_pin_volume`).
                if video_player::set_volume(volume.level) {
                    with_pin(|pin| pin.volume.playing_at = pin.volume.level);
                }
            } else {
                // FFmpeg sound: the loop settles it on its next tick via `PIN_AUDIO_VOLUME`
                // (`settle_pinned_audio_volume`).
                PIN_AUDIO_VOLUME.store(true, Ordering::Release);
            }
        }
        _ => {}
    }
}

/// Settle a level once wheel/drag has left it alone for `PIN_VOLUME_SETTLE_TICKS`: a knob is a burst
/// of notches, and one settle after the hand stops keeps claims in step with the player.
/// ORDER: quiet == 0 -> no-op; quiet > 1 -> decrement; last tick is held while a wheel glide is
/// pending (`pin_volume_target_pending`) and retried next tick; else quiet = 0 and
/// `settle_pin_volume()`.
pub(super) fn settle_pin_volume_after_quiet() {
    let quiet = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.volume.quiet))
        .unwrap_or(0);
    if quiet == 0 {
        return;
    }
    if quiet > 1 {
        with_pin(|pin| pin.volume.quiet = quiet - 1);
        return;
    }
    // Hold the last tick while the wheel's level is still gliding: settling mid-glide would settle
    // a level the bar has already left (`ramp_pin_volume`); retried next tick.
    if pin_volume_target_pending() {
        return;
    }
    with_pin(|pin| pin.volume.quiet = 0);
    settle_pin_volume();
}

/// Set by `settle_pin_volume` for an FFmpeg sound; drained next tick by `settle_pinned_audio_volume`
/// on the loop (the card clock and that player's level are the loop's).
pub(super) static PIN_AUDIO_VOLUME: AtomicBool = AtomicBool::new(false);

/// Whether the pinned sound is played by the Windows media engine (`playing_player == Player::Native`)
/// rather than ffplay; picks the level road — `video_player::set_volume` vs the mixer ask
/// (`ask_the_ffplay_its_level`). Asked of the player, not the probe (`playing_player`: a
/// normalization gain forces ffplay); false with no pinned owner / unplayable track.
pub(super) fn audio_preview_level_is_owed_to_the_engine() -> bool {
    let Some((path, _)) = pinned_media_owner() else {
        return false;
    };
    let Some(track) = audio_track::playable(&path) else {
        return false;
    };

    playing_player(&path, &track) == Player::Native
}

/// Give a pinned FFmpeg sound's player the pin's level through its mixer session (no restart/seek;
/// card clock untouched — `audio_session::ask_the_mixer`). `Native` sounds are skipped (the engine was
/// told live as the knob moved); a held sound has no ffplay process and `ask_the_ffplay_its_level` is
/// gated by `ffplay_holds_the_level`, so it is left alone — the next player begins at the pin's
/// level. Marks `AUDIO_CARD_DIRTY` when it reaches the ask so the card repaints.
pub(super) fn settle_pinned_audio_volume() {
    if !PIN_AUDIO_VOLUME.swap(false, Ordering::AcqRel) {
        return;
    }

    let Some((path, _)) = pinned_media_owner() else {
        return;
    };

    // Only ffplay needs this: the engine was given the level live as the knob moved, so Native
    // returns early.
    let Some(track) = audio_track::playable(&path) else {
        return;
    };
    if playing_player(&path, &track) == Player::Native {
        return;
    }

    if let Some(level) = pin_volume_level() {
        note_playback_trace!("volume audio settle {}", level);
        ask_the_ffplay_its_level(level);
    }

    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
}
