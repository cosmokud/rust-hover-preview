//! Small helpers shared across `preview_window`: mouse-message point decoding, text scroll target,
//! and pin hit-test predicates used by `window_proc`, `pin_input`, `event_loop`, `f3d_player` and `pin_info_panel`.

use super::*;

/// First-line scroll target `lines` away from the current text preview position (negative = up).
/// CONTRACT: `None` when no media/text preview is loaded or the lock is poisoned; clamped by
/// `TextPreviewState::scrolled_by` to `0..=max_first_line`.
pub(super) fn text_scroll_target(lines: i64) -> Option<usize> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .map(|scroll| scroll.scrolled_by(lines))
    })
}

/// Decode a mouse message `lparam` into signed `(x, y)`.
/// UNIT: GET_X_LPARAM/GET_Y_LPARAM semantics: low 16 bits x, high 16 bits y, each sign-extended from i16.
pub(super) fn message_point(lparam: LPARAM) -> (i32, i32) {
    let x = (lparam.0 & 0xFFFF) as u16 as i16 as i32;
    let y = ((lparam.0 >> 16) & 0xFFFF) as u16 as i16 as i32;
    (x, y)
}

/// Whether `(x, y)` in window client coordinates lands on a volume button: the pinned transport bar's
/// `Volume` part or a pinned audio card's `Volume` control.
///
/// WHY: `pin_input::pinned_press_on` closes the volume popup on any press except one on its button;
/// closing it here would make the button's release reopen it immediately (`pinned_transport_release`).
/// Both places draw the same control (bar strip vs audio card), so both are tested: `bar.top` is
/// subtracted for `pin_chrome::transport_part_at`, and `pin_audio_control_at` takes window coordinates.
pub(super) fn pin_point_is_volume_button(x: i32, y: i32) -> bool {
    let on_the_bar = pinned_transport_geometry().is_some_and(|bar| {
        y >= bar.top
            && pin_chrome::transport_part_at(bar.shape(), x, y - bar.top)
                == Some(pin_chrome::TransportPart::Volume)
    });

    on_the_bar
        || pin_state()
            .and_then(|pinned| {
                let pin = pinned.pin()?;
                Some(pin_audio_control_at(pin, x, y) == Some(CardControl::Volume))
            })
            .unwrap_or(false)
}

/// Whether a press on the pin's media content band belongs to the pin window rather than the media.
///
/// CONTRACT: `false` only when the loaded media has `text_state` (a pinned text page, worked edge to
/// edge: drag selects, margins place a line-end caret, scrollbar drags); `true` for every other kind
/// and when no media is loaded or the lock is poisoned.
/// WHY: non-text content is the window handle (pan/carry the pin, `pin_input::pinned_press_on`); a
/// text page must not carry the window from any press in its band (see
/// `src/ui/preview_window/tests/text_selection.rs::a_press_anywhere_on_a_page_of_text_is_the_pages_own`).
pub(super) fn pinned_content_is_the_pins() -> bool {
    CURRENT_MEDIA
        .lock()
        .map(|media| {
            media
                .as_ref()
                .map(|media| media.text_state.is_none())
                .unwrap_or(true)
        })
        .unwrap_or(true)
}
