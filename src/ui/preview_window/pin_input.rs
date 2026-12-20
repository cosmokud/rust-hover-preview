//! A hand on a pinned window: the move that carries it, the press that begins a drag, and the
//! caption, transport bar and volume button a press can land on.

use super::playback_trace::note_playback_trace;
use super::*;
use windows::Win32::Graphics::Gdi::ScreenToClient;
use windows::Win32::UI::WindowsAndMessaging::GetClientRect;

/// The point the pointer is at, in screen coordinates: what a drag is measured in, since a
/// window that is being resized moves its own origin out from under a client coordinate.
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

/// A point in a window's own coordinates as a place on the screen: what a press on the card's
/// menu is asked in, because the menu is drawn in a window of its own over the screen rather
/// than inside the card, and the card's own window is the one that holds the pointer and is
/// handed the press in its own coordinates (see `pin_menu_window`).
///
/// A point the window cannot place is answered as it stands, which is what a window standing in
/// for a real one in a test is handed: the screen and that window's own coordinates are the same
/// thing there, which is the only answer that keeps a test's own numbers meaningful.
pub(super) fn client_to_screen(hwnd: HWND, x: i32, y: i32) -> (i32, i32) {
    let mut point = POINT { x, y };
    if unsafe { ClientToScreen(hwnd, &mut point) }.as_bool() {
        (point.x, point.y)
    } else {
        (x, y)
    }
}

/// A place on the screen as a point in a window's own coordinates, with how wide that window's client
/// is: the rect a row of a band is counted in, and one no arithmetic over the box a pin is laid out
/// in can stand in for, because a window is not obliged to be standing where that box says it is (see
/// `pin_playlist::pin_playlist_hover_refresh`).
///
/// It is the inverse of `client_to_screen` and, unlike it, has no stand-in: a point a window cannot
/// place is a window this app has not got, and a row there is a row of nothing.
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

/// The media box a window box implies: the window less the caption above it and the transport bar
/// below it — or the window itself, for a kind whose chrome is drawn over its media and whose two
/// boxes are therefore one box (see `pin_overlay_chrome`).
///
/// `playlist` is the band a pinned sound's card grows under it, which is rows of the *window* and
/// none of the card: it is the inverse of `pinned_window_box_of` only together with that band, and a
/// road that gave a card the rows of its own band would lay the card out down a window it had grown
/// — and then measure the window as that card plus a band again, which is a card that stretches and a
/// window that walks off the screen one move at a time (see `pin_playlist` and `pinned_band_rows`).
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

/// What the pointer is doing on a pinned window, in the window's own coordinates: which caption
/// button it is over — a caption lights up as a pointer crosses it, the way a Windows one does —
/// and, while a press is being held, the drag or the resize it began.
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

    // A drag of the volume knob, which is a level being aimed rather than a window being moved
    // (see `pinned_volume_drag`).
    if pinned_volume_drag(hwnd, y) {
        return;
    }

    // And a drag of the pace's knob, which is a pace being aimed the same way (see `pinned_fps_drag`).
    if pinned_fps_drag(hwnd, y) {
        return;
    }

    // A drag along the transport bar, which is a seek being aimed rather than a window being
    // moved (see `pinned_transport_drag`).
    if pinned_transport_drag(hwnd, x) {
        return;
    }

    // A drag of the playlist band's own height, which is the band being given its size rather than
    // the window being carried: the window's top-left does not move for it (see
    // `pin_playlist::drag`).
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

        // A hand in one of the strips is a hand asking for that strip, and it is asked here as well
        // as on the loop's tick because a press can arrive in the same handful of messages as the
        // move that brought the pointer there: the loop would answer the question a tick too late
        // for a click that is already on its way (see `pin_chrome_near`). One strip at a time, the
        // way the tick asks it: it is the strip the pointer is in, not the window it is over.
        // A handover holds the strips down: a move must not bring one back over the film it is
        // taking the picture from (see `pin_chrome_is_held_down`).

        let hovered_changed = pin.hovered != hovered;
        pin.hovered = hovered;
        // The same question the loop's tick asks, asked of the point this move carries rather
        // than written into the state as a second, silent answer: a flag written here alone was
        // state the tick then found already true, so neither repaint ran and the strip the state
        // asked for stayed off the screen. The point is this move's own, carried into the box
        // the pin stands in (see `refresh_pin_chrome`).
        let window = pin.window_box();
        let chrome_changed =
            refresh_pin_chrome(pin, Instant::now(), Some((window.0 + x, window.1 + y)));
        (hovered_changed, chrome_changed)
    };

    // The same question of the transport bar, which is the other strip a pointer lights up.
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

    // And the sound's card's own row of buttons, which is the other strip a pointer lights up —
    // and the only one a sound has (see `pin_transport_kind`). Asked here as well as on the loop's
    // tick so that a press arriving in the same handful of messages as the move that brought the
    // pointer over a button finds it already lit.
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

            // The card's own paint is what shows the wash, and a card is a media frame rather than
            // chrome: repainting the window alone would redraw the *old* card with the old button
            // still lit under it (see `pin_audio_hover_refresh`, which is the same question asked
            // on the tick).
            if changed {
                AUDIO_CARD_DIRTY.store(true, Ordering::Release);
            }
            Some(changed)
        })
        .unwrap_or(false);

    // And the find bar's card over a pinned page, which lights the control under the pointer the way
    // a caption lights its own. It answers whether the card changed rather than whether the pointer
    // moved, because a repaint here is a band that copies the whole page frame (see `text_find::hover`).
    let find_changed = text_find::hover(x, y);

    // And the playlist band under a pinned sound's card, where a row a hand has come to is a name
    // that starts travelling across it (see `pin_playlist::hover`).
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

    // The strips are chrome now, so the change answers them here rather than waiting for the
    // loop's tick, which asks the same question and finds the answer already true (see
    // `sync_the_chrome_strips`).
    if chrome_changed {
        pin_chrome_strips::sync_the_chrome_strips();
    }
}

/// What the pointer's questions about a pinned window's caption need: how tall the strip is, the
/// scale it is drawn at, the window's own width, and what this pin's edges and buttons do.
pub(super) struct PinnedCaption {
    /// The strip itself, which is where the buttons are, what `button_at` is asked with, and what a
    /// point is inside or outside of. It is nothing at all for a sound, which is given no caption,
    /// so every question that starts `y < height` is asked and answered false — which is the whole
    /// of what keeps a sound's card a card and not a title bar with a picture under it.
    pub(super) height: i32,
    pub(super) dpi: u32,
    pub(super) width: i32,
    pub(super) frame: PinFrame,
    /// Whether this pin offers the caption's **Full Mode** button, the same question the painter
    /// and the hook's box strip ask (see `pin_chrome::Caption::full_mode`).
    pub(super) full_mode_offered: bool,
    /// Whether this strip is showing: the buttons are answers to a hand that has come for the
    /// caption, and a caption that is not drawn is not something a press may act on — what is under
    /// it then is the picture, which is a handle for moving the window (see `PinChrome`).
    pub(super) wanted: bool,
}

/// The caption button a point in the pinned window is on, if it is one a hand can have: a detached
/// window's own **Detach** answers nothing — it is drawn in the ink of the window being one of its own,
/// which is not an offer — so no pointer is ever said to be on it and no press is ever armed by it (see
/// `pin_chrome::Caption::detachable` and `app::detach`).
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
    let offered = !(detached
        && matches!(
            button,
            pin_chrome::CaptionButton::Detach | pin_chrome::CaptionButton::FullMode
        ));
    offered.then_some(button)
}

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
            // A caption that is showing, and its buttons are answered for wherever it drew them: a
            // narrow one has dropped the buttons it had no room for, and a bare one has dropped all of
            // them, so `button_at` finds nothing to press and what is under the pointer is the picture —
            // a handle for moving the window (see `caption_fits`).
            wanted: pin.chrome.caption
                && pin_chrome::caption_fits(width, pin.dpi, pin.frame != PinFrame::None),
        }
    })
}

/// Where the written line of a standing pin's caption was laid out, asked of the pin already in
/// hand: the facts are formatted against `info_mode`, which is read before the pin's lock is taken
/// (see `pinned_caption_text_layout`).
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

/// The caption's written line for the pin on screen, or nothing for a pin whose caption is not
/// drawn — the cache that paints it and the pointer that hovers or right-clicks it read one answer
/// (see `caption_text_layout`).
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

/// Which part of the pinned caption's written line a point in the window's own coordinates is on.
pub(super) fn pinned_caption_text_at(x: i32, y: i32) -> Option<pin_chrome::CaptionTextPart> {
    pinned_caption_text_layout()?.part_at(x, y)
}

/// Where a pinned window's transport bar is, as the pointer's questions about it need it: the
/// window's own width, the row the bar begins at, how tall it is, the scale it is drawn at, and
/// the transport's own state for the parts a press acts on.
pub(super) struct PinnedTransportBar {
    pub(super) width: i32,
    pub(super) top: i32,
    pub(super) height: i32,
    pub(super) dpi: u32,
    /// Whether the player behind the bar can be told anything, which is whether its parts are the
    /// pointer's to press at all (see `PinnedPreview::transport_live`).
    pub(super) live: bool,
    /// Whether the button at the bar's start is this app's own hold rather than a player's pause
    /// (see `PinnedPreview::transport_controllable`).
    pub(super) controllable: bool,
    /// Whether the bar belongs to a picture that plays rather than a film: its seek is the file's
    /// frames, and its FPS button is the first of the bar's two own controls (see `PinFps`).
    pub(super) animated: bool,
    /// Whether the bar is showing, which is the same question the caption's buttons are answered
    /// by: a bar that is not drawn is not a bar a press may act on (see `PinnedCaption::wanted`).
    pub(super) wanted: bool,
    /// The room the clock before the track is given, which is the width of its own digits: the
    /// track is laid out around it, so a press read against a bar the clocks were not measured for
    /// would be a press read against a track that is not drawn (see `clock_width`).
    pub(super) clock: i32,
}

impl PinnedTransportBar {
    /// The strip this bar was laid out in, as a question about its parts is asked.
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

pub(super) fn pinned_transport_geometry() -> Option<PinnedTransportBar> {
    let pinned = pin_state()?;
    pinned_transport_bar_of(pinned.pin()?)
}

/// The same bar asked of a pin a reader already has in hand: the readers that paint a menu are
/// already under the state's lock, and one lock asked twice on one thread is a hang (see
/// `pin_right_click_opens_menu`).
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

/// A press on a pinned window's transport bar, answering whether it was the bar's to act on: the
/// button pauses and resumes, and the bar is taken hold of where it was pressed.
///
/// A drag that is still going is not a seek — with FFmpeg it would be a player restarted for
/// every pixel of the drag — so what a press on the bar does is put the playhead under the hand
/// and what the release does is take the file there (see `seek_pinned_playback`).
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
            // A picture that plays is paused where it is pressed or resumed where it was stopped,
            // the way a film's button is: the press is the button lit, and the release is what it
            // does (see `pinned_transport_release`).
            update_pin_transport(|transport| transport.pressed = Some(part));
        }
        pin_chrome::TransportPart::Seek => {
            let share = pin_chrome::transport_share_at(bar.shape(), x);
            let aim = pin_state().and_then(|pinned| {
                pinned
                    .pin()
                    .and_then(|pin| pin_seconds_at(&pin.transport, share))
            });

            // A picture that plays is not measured in seconds of a player behind it: the track
            // runs from its first frame to its last, and a press on it names the frame to take the
            // file to (see `AnimationPlayback` and `pin_frame_share`).
            //
            // **The press holds the picture where the hand landed and takes it to that frame at
            // once**, which is the whole of what a drag of one is: a frame at a time, under a hand
            // that is reading them, and the picture standing still until the hand lets go (see
            // `hold_the_picture_on_its_frame`).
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

            // **A press with no second to seek to claims nothing at all, and that is the whole of
            // what this arm refuses.** There is no aim to move and no film to hold, so nothing
            // below has anything to arm — but the capture at the end of this function is taken by
            // the press whatever the arm decided, and every release arm answers out of what the
            // press armed. A press that armed nothing therefore left the window holding the
            // pointer for the rest of the process, and every mouse message on the desktop arrived
            // here instead of at whatever it was aimed at: a pin whose title bar, edges and bar had
            // gone dead and whose cursor kept the last edge's shape, until the app was closed.
            //
            // Which is what a pin is between a file step and the probe that answers for the file in
            // it: the bar is drawn before the length is known, so the band is seekable and the file
            // has no second in it yet. Answering the press rather than refusing it is what made
            // that window unusable (see `release_pin_capture`, which is where the pointer a press
            // arms nothing for is given back).
            if !seek_press_arms(aim) {
                return false;
            }
            update_pin_transport(|transport| {
                transport.seeking = aim;
            });
            // **The hand takes the bar and the film plays on**, which is the whole of what a press
            // on the track does to the player. The end belongs to the release, where the second is
            // known: FFmpeg's player is taken to one by being ended and begun again, and there is no
            // reason for that end to happen while the hand is still choosing — a player stopped at
            // the press is a film that stops the moment the hand lands on the track and stays
            // stopped for the whole of the drag, which is a pause rather than a seek. So the cover,
            // the end and the relaunch are the release's own (see `pinned_transport_release`), and a
            // film mpv draws is ended at neither end of the gesture (see `mpv_ipc`).
        }
        // The volume button is held rather than acted on where it is pressed, like every button a
        // window has: what a click does is open the popup or put it away, and that is a release
        // (see `pinned_transport_release`).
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

/// Where a drag along the bar has taken the playhead: the share of the bar under the hand turned
/// into a second of the file, for a file whose length is known.
///
/// The length is asked for the way the bar *draws* one rather than read out of what was written
/// down when the pin was taken up: a container that does not say how long it is, and a length the
/// probe could not read, are both filled in from the engine's own answer — so a bar that draws a
/// length and a bar that can be dragged to one are the same bar rather than two questions that
/// can disagree.
pub(super) fn pin_seconds_at(transport: &PinTransport, share: f64) -> Option<f64> {
    pin_duration(transport).map(|duration| (duration * share).clamp(0.0, duration))
}

/// Carry a drag along the transport bar: the playhead follows the hand, and the file is taken
/// there only when the pointer lets go.
///
/// A picture that plays is the exception and the whole of why a drag of one is a scrub: its track
/// names frames rather than seconds of a player, so the frame under the hand is shown while the
/// hand is still moving — one frame at a time, out of the run the media already holds (see
/// `show_the_frame_of_the_file`).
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

        // A move inside the frame the hand is already on is a playhead that has not moved in the
        // file, which is a frame painted for nothing.
        if previous != frame {
            if let Some(frame) = frame {
                // **The picture is shown the frame at once where the run holds it**, and the
                // nearest frame that is where it does not: a hand on the track is shown where the
                // file is going while the stream that is already filling the run catches up, rather
                // than a picture left standing on the frame the drag began on. Nothing is decoded
                // and nothing is installed for it (see `show_the_frame_of_the_file`).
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

/// What a release on the transport bar does: a click on the button pauses or resumes, and a drag
/// that has let go of the bar takes the file to where the hand stopped.
pub(super) unsafe fn pinned_transport_release(
    hwnd: HWND,
    x: i32,
    y: i32,
    window: &dyn PinWindow,
) -> bool {
    let (part, seeking, seeking_frame, transport) = {
        // An arm that declines does not touch the pointer, and this arm declining is the ordinary
        // case: a release on the caption is a hand on a title bar, and the bar has nothing to say
        // about it. Letting go of the pointer here would re-enter `pin_capture_lost` before the
        // caption's own arm had read what the press armed, and that road drops the pressed button
        // out from under it — so every button on a pinned window would be a button that does
        // nothing. The capture a press takes is given back by the arm that owns it, and by the
        // procedure's own last resort where no arm owns it (see `release_pin_capture`).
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

    // Through the window seam rather than a bare `ReleaseCapture` so a test can stand in the
    // re-entrancy of `WM_CAPTURECHANGED`; on the machine the two are the same release, the press
    // having taken the capture.
    release_the_pointer(window, hwnd.0 as isize);

    if let Some(part) = part {
        // A button is clicked where the pointer is still on it, which is the rule every caption
        // button of this app's follows.
        let still_on_it = pinned_transport_geometry()
            .map(|bar| {
                y >= bar.top
                    && pin_chrome::transport_part_at(bar.shape(), x, y - bar.top) == Some(part)
            })
            .unwrap_or(false);

        if still_on_it {
            // Whether that button is this app's own hold, which is a question about the bar and
            // not about the part: a picture that plays carries the hold, and a film the player's
            // pause (see `PinnedPreview::transport_controllable`).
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

    // A drag of the bar: the file is taken to the second the hand stopped at, which is the one
    // moment an FFmpeg player is ended and begun again (see `seek_pinned_playback`). The film was
    // playing under the hand until this moment — the press ends nothing (see
    // `pinned_transport_press`) — and it goes on being the picture while the replacement opens the
    // file: the registration standing in the pin's host is what covers a relaunch.
    // A picture that plays settles on the frame the hand stopped on, which is the frame the drag was
    // already showing — the frame painted beside the run in hand, or the run's own nearest one — and
    // it plays on from there rather than from where the hand began (see `settle_the_picture_on`).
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
            // The frame painted beside the run goes with the hand, and the picture plays on from the
            // nearest frame the file has given it: nothing is decoded and nothing installed for it
            // (see `settle_the_picture_on`).
            settle_the_picture_on(frame);
        }
        render_layered_preview(hwnd);
        return true;
    }

    if let Some(seconds) = seeking {
        // The aim is put back into the transport before any road below can paint from it: letting go
        // of the pointer above re-entered `pin_capture_lost`, and that road takes the aim with it —
        // a capture taken away is a drag abandoned. The transport is what the strips and the bar are
        // painted from, so without this the strip under the hand stood at the second the player's own
        // clock had reached until the relaunch rebased it: the frame that flashed at the release, for
        // as long as the kill and the spawn took. Nothing is left standing by it either, because
        // every road that takes a file somewhere clears the aim itself (`begun` and `sought`).
        if current_media_type() == Some(MediaType::Video) {
            update_pin_transport(|transport| transport.seeking = Some(seconds));
        }

        if let Some((path, content, _, _)) = pinned_playback_state() {
            // **Nothing is taken off the screen here**, and that is the whole of the order: the
            // player the hand was watching keeps drawing, its source keeps the registration, and the
            // player taking its place is begun behind it (see `seek_pinned_playback`). Only the roads
            // that end a player relaunch: a film the media engine draws is told where to go and gets
            // there itself, and mpv's is a command written down its pipe and answered while the film
            // runs (see `mpv_ipc`).
            seek_pinned_playback(&path, content, seconds);
        }
    }

    render_layered_preview(hwnd);
    true
}

/// The popup a pin's volume button opens, as the pointer's questions about it need it: where it
/// is, or nothing when it is not up.
///
/// It is one question answered for two kinds, and it is asked of the pin rather than recomputed at
/// each of the four places that want the panel — which is what keeps the panel a press is answered
/// against the panel that is drawn. A kind with a transport bar hangs it off that bar's own volume
/// button, and a sound hangs the very same panel off the button on its card instead (see
/// `pinned_audio_volume_popup` and `pin_chrome::volume_popup_from_button`).
pub(super) fn pinned_volume_geometry() -> Option<pin_chrome::VolumePopup> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;

    pin.volume.open.then(|| pinned_volume_panel(pin)).flatten()
}

/// Where *this* pin's volume button opens its panel from, whichever of the two buttons it is: the
/// transport strip's own where the pin has a strip, and a sound's card for a pin whose controls are
/// the card's — one panel, hung from a button either way (see `pin_chrome::
/// volume_popup_from_button`).
///
/// It takes the pin rather than asking for the one that is installed, because two of its four
/// callers are handed a pin they are already holding and one of them is a tick: a popup answered
/// against a window other than the one under the hand is a panel that closes when it should not
/// (see `refresh_pin_volume`).
pub(super) fn pinned_volume_panel(pin: &PinnedPreview) -> Option<pin_chrome::VolumePopup> {
    // A drag holds the box it began on: chrome and card re-lay out under the hand, and a groove that
    // moved would draw the thumb away from the pointer (see `PinVolume::held`).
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

/// Where the pin's volume button is drawn, in the window's own coordinates: the
/// transport strip's own where the pin has a strip, and the sound card's for a pin whose
/// controls are the card's.
///
/// The button and not only the panel, because the wheel over the button is the same level
/// being turned and the popup is kept open while the pointer is on it (see
/// `app::seam::PIN_VOLUME_REGION` and `refresh_pin_volume`).
pub(super) fn pinned_volume_button(pin: &PinnedPreview) -> Option<RECT> {
    // A picture that plays has no level and no button to open one: a file of frames has no sound
    // for a level to be a level of, and a speaker drawn there would be a control that does nothing
    // (see `transport_layout`).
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

/// The screen-space box a wheel notch over a pin's volume control belongs to is published, by the tick
/// that has the pin in hand, to the wheel hook: resolving it needs `PIN_STATE`, which the preview
/// thread holds through each tick, and a hook that waited there would stall every wheel message on the
/// desktop — one that gave up on the lock, which is what this used to do, dropped about half the
/// notches of a turned wheel to Explorer instead (see `app::seam::PIN_VOLUME_REGION`).
/// Publish the box a wheel notch over `pin`'s volume control belongs to, or clear it where there
/// is no pin (see `PIN_VOLUME_REGION`).
///
/// Called by the tick that already has the pin, and by the two roads that change the box between
/// ticks — the panel opening or closing and the pin coming up or down — so the first notch after a
/// popup opens matches the panel it opened.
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

/// Take the published box away, for a pin that is no longer up (see `publish_pin_volume_region`).
pub(super) fn clear_pin_volume_region() {
    crate::app::seam::PIN_VOLUME_REGION.publish(None);
}

/// Publish the box a wheel notch over `pin`'s pace control belongs to, or clear it where there is
/// no pin (see `PIN_FPS_REGION` and `publish_pin_volume_region` for what this is not being asked
/// through the lock).
///
/// It is the union of the button and, while it is up, the panel hanging off it, so that the first
/// notch after the panel opens is answered by the panel rather than by nothing.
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

/// Take the published box away, for a pin that is no longer up (see `publish_pin_fps_region`).
pub(super) fn clear_pin_fps_region() {
    crate::app::seam::PIN_FPS_REGION.publish(None);
}

/// Where a pinned sound's card's volume button opens its panel from, in the window's own
/// coordinates: the card fills the pin's media box and is drawn in the band between the chrome's
/// (see `pinned_band_rows`), so the box the card lays its row out in is the box the window draws
/// it at, moved down by the band's own row.
///
/// Nothing about the two windows standing in each other's place applies to it — the panel floats
/// over this app's own card rather than over a player's window, so there is no window to put in
/// front and no tick to hold off (see `pin_volume_open`).
#[cfg(test)]
pub(super) fn pinned_audio_volume_popup(pin: &PinnedPreview) -> Option<pin_chrome::VolumePopup> {
    let (width, _) = pin.window_size();
    Some(pin_chrome::volume_popup_from_button(
        pinned_audio_volume_button(pin)?,
        width,
        pin.dpi,
    ))
}

fn pinned_audio_volume_button(pin: &PinnedPreview) -> Option<RECT> {
    if !pin_shows_an_audio_card(pin) {
        return None;
    }

    let (top, _) = pinned_media_band_rows(pin);

    // The button's own box, from the card's own arithmetic rather than from anything kept beside
    // it: a popup hung off a button that has moved is a popup that is not where its button is
    // (see `audio_preview::control_box`). The button is asked of the options the card is
    // drawn with rather than of the configuration, so a popup opened after a change to
    // Audio Scaling hangs off the button as the card drew it (see `pinned_audio_options`).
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

/// Whether the popup's knob is being held.
pub(super) fn pin_volume_dragging() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.volume.dragging))
        .unwrap_or(false)
}

/// A press on a pinned window's volume popup, answering whether it was the popup's: the knob is
/// taken hold of where the hand landed, which is the level it is drawn at from there.
///
/// The panel is the target rather than the groove inside it: a level is aimed at with the whole of
/// what is drawn, and a hand a few pixels off a six-pixel groove is a hand that meant to move it.
/// It is asked before anything else the band could be — what is under the popup is the picture it
/// floats over, and a press there is not a hand on that picture.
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
    // **The press does nothing to the player.** FFmpeg's player cannot be told a level, so the
    // player that plays at the new one is begun at the release — one relaunch for the change
    // (see `settle_pin_volume`), and the film plays on under the hand until then.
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

/// Carry a drag of the volume knob: the knob follows the hand, and the level of a player that can
/// be told one follows it too (see `set_pin_volume`).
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

/// A release on the volume popup: the knob is let go, and the player that takes a level only by
/// being started at one is settled with it (see `settle_pin_volume`).
pub(super) unsafe fn pinned_volume_release(hwnd: HWND, window: &dyn PinWindow) -> bool {
    let dragging = {
        // Declining is free of side effects, for the same reason it is in the transport arm above,
        // and this arm is asked of every release on a pinned window before any other.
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
        // The knob was taken hold of by a press and let go of again by whatever stood between that
        // press and this release — the swap's own reconcile above all, which drops the drag state
        // so a dead aim cannot answer (see `reconcile_swap_take_up`). Nothing here is armed, so
        // there is no capture of this arm's to give back.
        return false;
    }

    // Through the window seam rather than a bare `ReleaseCapture` so a test can stand in the
    // re-entrancy of `WM_CAPTURECHANGED`; on the machine the two are the same release, the press
    // having taken the capture.
    release_the_pointer(window, hwnd.0 as isize);
    settle_pin_volume();
    render_layered_preview(hwnd);
    true
}

/// Whether the pointer is on the FPS button of a bar that has one.
pub(super) fn pin_point_is_fps_button(x: i32, y: i32) -> bool {
    pinned_transport_geometry().is_some_and(|bar| {
        y >= bar.top
            && pin_chrome::transport_part_at(bar.shape(), x, y - bar.top)
                == Some(pin_chrome::TransportPart::Fps)
    })
}

/// The popup a pin's FPS button opens, as the pointer's questions about it need it: where it is,
/// or nothing while it is not up.
///
/// It hangs off the FPS button's own box, the way the volume panel hangs off the volume button's,
/// and the two are one panel placed from two boxes rather than two panels (see
/// `pin_chrome::volume_popup_from_button`).
pub(super) fn pinned_fps_geometry() -> Option<pin_chrome::VolumePopup> {
    let pinned = pin_state()?;
    pinned_fps_panel(pinned.pin()?)
}

/// Where this pin's FPS button opens its panel from (see `pinned_fps_geometry`).
pub(super) fn pinned_fps_panel(pin: &PinnedPreview) -> Option<pin_chrome::VolumePopup> {
    // A drag holds the box it began on, for the volume panel's own reason: chrome and card re-lay
    // out under the hand, and a groove moved would draw the knob away from the pointer.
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

/// Where the FPS button is drawn, in the window's own coordinates.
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
        // The pace's button is the bar's far end, which a picture that plays carries beside its
        // own hold — neither of them the player's (see `BarShape::controllable`).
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

/// Whether the FPS knob is being held.
pub(super) fn pin_fps_dragging() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.fps.dragging))
        .unwrap_or(false)
}

/// Take the pace back to the file's own: what a double-click on the pace's slider does.
///
/// A pace a hand set is a pace a second press takes back to the file's — the zero of this slider is
/// the file rather than a level of nothing, so a reset is `wanted` cleared to `None` and the pace the
/// pin opened at standing again (see `PinFps::detected`). The picture is rebased onto the clock here
/// rather than left where it stood, because a drag or a wheel long enough to move the pace a long way
/// would otherwise have the loop catch up a stretch of frames in one tick. The panel stays up: the
/// press was on it, and what it says next is the file's own pace.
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

/// A press on a pin's FPS popup: the knob is taken hold where the hand landed, and the pace is
/// drawn there.
///
/// A press that is the second of a pair is the slider being put back to the file's own pace rather
/// than a pace being set from the row it landed on (see `reset_pin_fps`). `double_click` is the
/// caller's answer rather than this arm's own, because asking again would remember the press twice
/// and there would never be a pair (see `pinned_press_on`).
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

/// Carry a drag of the FPS knob: the knob follows the hand, and the picture's pace follows it.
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

/// A release on a pin's FPS popup: the knob is let go, and the pace it was left at stands.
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

/// Put the pace a hand asked for onto the picture on screen, and onto the frames it is to play from
/// here: the delays the file's own frames wait are scaled by the pace asked for against the pace the
/// file keeps, so that the relationship between them stays where its author put it (see
/// `AnimationPlayback::delay_scale`).
pub(super) fn set_pin_fps(pace: u32) {
    let pace = pace.clamp(1, current_animated_fps_max());
    with_pin(|pin| {
        pin.fps.wanted = Some(pace);
        // A drag or a tray row is a pace in hand: it is played at once, and no glide left over from
        // a wheel notch before it is carried on with (see `ramp_pin_fps`).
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

/// Open the FPS popup, or put it away: what a click on the FPS button does.
pub(super) unsafe fn toggle_pin_fps(hwnd: HWND) {
    let open = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.fps.open))
        .unwrap_or(false);
    set_pin_fps_open(hwnd, !open);
}

/// Put the FPS popup away, answering whether it was open — which is whether the window owes a
/// repaint for it.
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
        // The hook reads the published box rather than this lock, so the panel's own box has to be
        // out before the next notch arrives (see `publish_pin_fps_region`).
        publish_pin_fps_region(Some(pin));
    }

    if open {
        raise_pinned_window(hwnd);
    }
    render_layered_preview(hwnd);
}

/// Open the volume popup, or put it away: what a click on the volume button does.
///
/// Opening it puts the pin's window above the player's, because what the panel floats over is the
/// media — and the media of a video FFmpeg plays is a window of somebody else's standing in that
/// band, asserted over this one. The tick that keeps that window in front of Explorer is held off
/// while the popup is open (`pin_volume_open`), which is the whole of what the two windows owe each
/// other; nothing has to be done when it closes, since the pin's window is transparent wherever it
/// is not painting and the player is in front of it again on the tick.
///
/// For a sound the panel floats over this app's own card instead, so raising the window is
/// harmless rather than necessary — which is why this function asks nothing about the kind (see
/// `pinned_audio_volume_popup`).
pub(super) unsafe fn toggle_pin_volume(hwnd: HWND) {
    let open = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.volume.open))
        .unwrap_or(false);
    set_pin_volume_open(hwnd, !open);
}

/// Open the FPS popup where it is not already open: what a wheel notch over the FPS button does
/// before it moves the pace, so the slider it is turning is the one the user sees (see
/// `take_pin_fps_delta`).
pub(super) unsafe fn open_pin_fps(hwnd: HWND) {
    set_pin_fps_open(hwnd, true);
}

/// Open the volume popup where it is not already open: what a wheel notch over the volume button
/// does before it moves the level, so the slider it is turning is the one the user sees (see
/// `take_pin_volume_delta`).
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
        // The hook reads the published box rather than this lock, so the panel's own box has to be
        // out before the next notch arrives (see `publish_pin_volume_region`).
        publish_pin_volume_region(Some(pin));
    }

    if open {
        raise_pinned_window(hwnd);
    }

    // A sound's card is a media frame and its volume button is one of the card's own pixels: the
    // card has to be painted again for a popup opening or closing to be seen at all, and
    // repainting the window alone would redraw the old card (see `set_pin_volume`).
    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
    render_layered_preview(hwnd);
}

/// Put the pin's window above the window standing in its media band, without taking the focus and
/// without moving anything: the order the tick keeps for the player, asked the other way round for
/// as long as a volume popup is open.
///
/// **A pin that does not hold the front is not raised at all.** It holds no band there, and one
/// put over every other window on the machine the moment its chrome came up — or its volume panel,
/// or the film beneath it was placed — is a window in front of whatever the user is working in
/// without having been asked to be. What the chrome and the panel are owed is the film's place, and
/// the film is moved instead: put directly below the pin it is out of the way of both, and the pair
/// keeps the place the user's own clicks gave it (see `put_player_under_the_pin`).
pub(super) unsafe fn raise_pinned_window(hwnd: HWND) {
    if !pin_holds_the_front() {
        put_player_under_the_pin();
        return;
    }

    if let Some((window, width, height)) = pinned_window_box() {
        // The pair's band, then the chrome's own box: a film's host that owns the chrome takes the
        // band and Windows puts the chrome in it, so the picture is raised with the chrome rather than
        // left under the program the chrome was raised over (see
        // `pin_film_host::place_the_pin_in_the_band`).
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

/// Whether a press on a pinned window is the second of a double-click, remembering it as the one
/// the press after it is read against.
///
/// A double-click is two presses inside the time Windows reads one in and inside the box it lets
/// the pointer wander in between them, and both of those are the machine's own answers rather than
/// numbers chosen here — the same measures Windows itself would have counted on a window whose
/// class had asked to be sent double-click messages (see `within_double_click`). The class has
/// not, and cannot: that style takes the second `WM_LBUTTONDOWN` of every double press away, and a
/// double press on a caption button is two commands on purpose (see `PinnedPreview::last_press`).
///
/// Every press is remembered, wherever on the window it landed, and only the arms that would carry
/// the window ask the answer: two presses of a caption button are two commands, and a pair of them
/// there is not a request to move anything (see `press_carries_the_pin`).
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

/// Whether two presses of one window are one double-click, by the machine's own rule: the second
/// inside the time Windows reads a double-click in, and inside the rectangle it lets the pointer
/// wander in between the two — a rectangle read as its reach from the first press, which is half of
/// what `GetSystemMetrics` answers with.
///
/// Both are read from the mouse settings rather than written down here, because a hand that
/// double-clicks a pin is the same hand double-clicking a folder in the listing behind it, and the
/// two gestures have to mean the same thing to it.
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

/// What a press on the media does when the picture it shows is bigger than the window it is in: takes
/// the pointer for the picture rather than for the window, answering whether there was one to take.
///
/// Whether there is one is the wheel's own view and nothing else: a picture that fills its window has
/// nowhere to be carried, so a press on one is the window's own handle exactly as it has always been
/// (see `PinZoom::picture_box` and `press_carries_the_pin`).
///
/// The pan is read out of the pin here and not into the drag by `begin_pin_drag`, because it is the
/// place the drag is measured *from* rather than anything the window is asked: a drag that added the
/// pointer's travel to the pan as it went would be a drag that accumulated its own rounding, and one
/// measured from where the hand took hold is the same answer however many moves it is asked in.
///
/// It is behind `PinWindow` for the same reason `begin_pin_drag` is: what decides *whether* there is
/// a pan to begin with is a question about the pin, and the pointer it is then taken with is the
/// machine's — so the decision is the half a test can stand a window in front of.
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

/// What a press that would carry the window does: the drag the hand asked for — or, where the
/// press is the second of a double-click and the configuration asks for it, the window put in the
/// middle of the screen it stands on, with no drag begun and nothing carried. A pair asks the loop
/// for the window's size back first wherever the configuration has that too, and is the move alone
/// where it has not (see `reset_pinned_size` and `centre_pinned_window`).
///
/// Nothing is taken hold of for a pair: the first press of the two was a drag the hand let go of
/// where it began, and a window moved out from under a press still holding the pointer would have
/// the next pointer move carry it back to where the first one started.
unsafe fn press_carries_the_pin(hwnd: HWND, double_click: bool, window: &dyn PinWindow) {
    if double_click && pin_double_click_center() {
        // A size is what a media is laid out at rather than a place it is carried to, so the reset
        // is asked for on the loop's own road — the one the maximize button asks its box on, where
        // the file is measured off the pin's lock and the box is decided (see `reset_pinned_size`).
        if pin_double_click_reset_size() {
            ask_pin(PinCommand::ResetSize);
            return;
        }

        centre_pinned_window(hwnd);
        return;
    }

    begin_pin_drag(hwnd, window, PinDragAction::Move, true);
}

/// A press on a pinned window, answering whether it was the pin's to act on.
///
/// Four things a press can be, in the order a hand finds them: an edge of the window, which begins
/// a resize, one of the caption's buttons, the rest of the caption — which is a title bar, and
/// beginning a move is what a title bar does — and the media itself, which moves the window under
/// a hand that drags it. What is inside the media is left to the media: a text preview's scrollbar
/// and its selection are the pointer's own, and a press on either is not a move.
///
/// The frame is asked about before the caption, which is the order Windows itself has and the
/// order the two are drawn in: the band along the top of a window is over the strip the caption is
/// painted in, so a caption asked about first swallows the top edge and the two corners at the top
/// of the window — three of the eight places a window can be resized from, and the three a hand
/// reaches for on a window it wants wider. What the caption keeps is everything outside the band,
/// which is where its buttons are: a corner's share of a button is a resize, and the rest of it is
/// the button, exactly as it is on a window whose frame the system draws.
///
/// **The window is a parameter rather than a fact of the module**, because the two things a press asks
/// of one — where the pointer is, and the capture the drag takes — are the half a test stands a
/// recorder in front of (see `PinWindow`). Nothing else about the press is the window's: what a point
/// means is the pin's.
pub(super) unsafe fn pinned_press_on(hwnd: HWND, x: i32, y: i32, window: &dyn PinWindow) -> bool {
    // Whether this press is the second of a pair, asked before any of the arms below so that one
    // answer serves the whole window: what a pair means is the window put in the middle of its
    // screen, and the two arms it is put to are the two a press carries the window from (see
    // `pin_double_click_press`).
    let double_click = pin_double_click_press(x, y);

    // **An edge of the window is the window's before any panel floating over it**, since a panel is
    // not a frame and a press in the frame's band is the only place a resize can begin. A panel hung
    // off a bar reaches toward the window's right and bottom edges, and a press in that band taken by
    // the panel is a window that cannot be resized from two of its four sides while the panel is up.
    //
    // A pair on an edge belongs to the window's own road, as it always has: what a pair means is
    // settled by the arms a press carries the window from (see `press_carries_the_pin`), which the
    // `!double_click` below is what keeps the pan from taking the first press of.
    let Some(caption) = pinned_caption_geometry() else {
        return false;
    };
    let framed = caption.frame != PinFrame::None;

    if framed {
        // **The edge is found on the window that is really there**, whose client box is read live
        // where one can be read — the same lesson `begin_pin_drag` is written on, and the one the
        // pointer's own shape is read by: a window a maximize, a display change or a swap's held box
        // has left a different size than the pin remembers is a window whose whole middle is an edge
        // of the remembered box, so a press meant to carry the window resized it instead. The
        // remembered box is the answer where no client box can be read, which is what a test's pin
        // is (see `pinned_press_on` and `pin_resize_edge`).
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

    // A panel the pace is being set on floats over the media the press would otherwise be aimed at,
    // so it is answered before the bands and the corners are (see `pinned_fps_press`). The level's
    // panel is the same answer one control along, and it is answered here rather than by
    // `press_the_pin` so that a panel over an edge is still the edge's (see `pinned_volume_press`).
    if pinned_fps_press(hwnd, x, y, double_click) {
        return true;
    }
    if pinned_volume_press(hwnd, x, y) {
        return true;
    }

    // Anything but the volume button itself puts its popup away: the panel floats over the media,
    // and a hand that has come for the picture, the title bar or an edge is not a hand on the
    // level. The button is left out because a click on it is what puts the popup away — closing it
    // here would have the release open it straight back up (see `pinned_transport_release`).
    // Both panels are put away by a press anywhere but the two buttons they came out of, since
    // either floats over the media a press is usually aimed at (see `pin_point_is_volume_button`
    // and `pin_point_is_fps_button`).
    if !pin_point_is_volume_button(x, y) && close_pin_volume() {
        render_layered_preview(hwnd);
    }
    if !pin_point_is_fps_button(x, y) && close_pin_fps() {
        render_layered_preview(hwnd);
    }

    // The window's own menu, while its panel is up, and before the bands and the edges it is
    // drawn over: a panel that reaches across the caption or the transport bar is a panel whose
    // rows have to be answerable there too, and one asked about after them would be a row the
    // chrome swallowed for a drag or a seek. A press the panel holds no row at is a press that has
    // left the menu, which puts it away (see `pinned_menu_press`).
    //
    // It is answered on the screen rather than in the window's own coordinates, because that is
    // where the panel is drawn: in a window of its own over the screen (see `pin_menu_window`).
    let (menu_x, menu_y) = client_to_screen(hwnd, x, y);
    if pinned_menu_press(hwnd, menu_x, menu_y) {
        return true;
    }

    // **And then the playlist band, before anything the card itself owns.** The band is the pin's own
    // rows and none of it is the card's: a press on one picks it, a second press shows the file it is,
    // and a press on either of the window's edges is the band's height being dragged. Asked after the
    // card's arms instead, every one of those presses was a press on a card that has no rows down
    // there — a band nothing could be clicked in, and nothing double-clicked either (see
    // `pin_playlist::press`).
    if pin_playlist::press(hwnd, x, y, double_click) {
        return true;
    }

    // **A press the band did not take is the hand leaving its search field.** The block above answers a
    // press on the band itself, and a press anywhere else on the pin is a caret moving out of the field
    // — the query it typed stays applied, because the list under the press is the list it asked for (see
    // `pin_playlist::blur_the_search`).
    if pin_playlist::search_has_focus() {
        pin_playlist::blur_the_search();
        render_layered_preview(hwnd);
    }

    // The window's own edge was asked about at the top of this function, before any panel floating
    // over it, so a press in the frame's band has already begun its resize and is not asked again
    // here (see the edge arm above and `pinned_caption_geometry`).
    if y < caption.height {
        // A press on the caption is the page letting go of the reader's focus: its walk, its buttons
        // and the empty drag area alike, which is the whole of the scope the user chose for this. Every
        // other place on the pin — an edge above this arm, the transport bar, the find bar, the
        // scrollbar, the menu, the wheel — leaves the page focused (see `text_caret::page_has_focus`).
        text_caret::unfocus_page();

        // The buttons are drawn over the picture only while the chrome is there to be used: with
        // it gone, the strip across the top of a pinned picture is the picture, and a press on it
        // is the handle every other part of the media is (see `PinChrome`). A kind with no caption
        // has no strip at all, so nothing is answered from here and every press below it is the
        // card's own (see `pinned_caption_height`).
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

    // The transport bar, which is the strip along the bottom of a kind that plays.
    if pinned_transport_press(hwnd, x, y) {
        return true;
    }

    // And then the four controls a sound's card carries, which are drawn on the card rather than in
    // a strip of their own, and so are asked of before the media becomes a handle for moving the
    // window: a button is a button, and a hand on the rest of the card is still a hand carrying the
    // window (see `pinned_audio_control_press`).
    if pinned_audio_control_press(hwnd, x, y) {
        return true;
    }

    // **A model's band is the scene's and never the window's**: a press there turns the model rather
    // than carrying the pin, and it is asked last because the chrome's own rows above it are the pin's
    // (see `f3d_player::press_the_models_band`).
    if f3d_player::press_the_models_band(hwnd, x, y) {
        return true;
    }

    if pinned_content_is_the_pins() {
        // A picture the wheel has taken inside its window is carried by the hand rather than the
        // window: the press that would move the window moves what is inside it instead. A pair of
        // presses is left to the window's own road whatever the picture is doing — a double-click is
        // what puts a window in the middle of its screen, and a pan begun under it would be the first
        // press of the pair taken from the second (see `press_carries_the_pin`).
        if !double_click && begin_pin_pan(hwnd, window) {
            return true;
        }

        press_carries_the_pin(hwnd, double_click, window);
        return true;
    }

    false
}

/// The press on this app's own window, for the tests that ask what a point of the pin means rather
/// than what a window was asked to do (see `pinned_press_on`).
#[cfg(test)]
pub(super) unsafe fn pinned_press(hwnd: HWND, x: i32, y: i32) -> bool {
    unsafe { pinned_press_on(hwnd, x, y, &Win32PinWindow) }
}

/// A press on a pinned window's own frame, and the keyboard the press asks for — **in that order, and
/// the order is the whole of what this function is**.
///
/// **The pointer is taken before any window work.** A pin the user has not clicked is not the window
/// the foreground is in, and a press on one has two things to do: begin the drag or the resize the
/// press means — which is the pointer taken for this window, so that the moves that follow arrive
/// here — and make the pin the window the user is in. The second is window-manager work that is
/// synchronous and can be long: `SetForegroundWindow` and `SetFocus` deliver messages back into this
/// thread, and the window the keyboard is taken from is a window of this app's often enough that the
/// ordinary window behind it has to be found (see `pin_take_focus`). Asked first, that work stands
/// between the press and the pointer — and a first press whose moves have nowhere to go is a drag
/// that does nothing until the hand lets go and presses again, which is the user's "the first
/// click-and-hold does nothing, the second works".
///
/// `wants_the_keyboard` is the caller's answer to *the pin is not the window the user is in*: asked of
/// Windows by the window procedure rather than here, and staged by a test that has no desktop.
///
/// **A press inside a document's box is the document's**, and it is answered here rather than passed
/// into the chrome: nothing is carried, nothing is resized, and the keyboard is not taken back from
/// Chromium. Our chrome claims input only on its own strips — the caption row and the frame margin
/// around the viewer — and the band between them is neither (see `a_documents_press`).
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

/// Whether a press on this app's own window belongs to the document standing in its band rather than to
/// the window.
///
/// **It is the box the viewer stands in, and nothing else**: the pin's content band less the margin the
/// viewer is inset by, which leaves the caption row above it and that margin around it the pin's — a
/// hand on either still carries and resizes the window, and a hand inside the document is Chromium's
/// (see `the_documents_area` and `PIN_DOCUMENT_MARGIN_PIXELS`).
///
/// A pin with no viewer up answers no: with nothing of Chromium's in the band, the band is the pin's
/// raster, and a press on it is the handle every other picture's band is.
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

/// A press on one of the controls a pinned sound's card carries: the walk either side of the
/// play/pause button, the bar itself, and the button that opens the volume popup — the four
/// controls drawn on the card's own row rather than in a strip of the window, and the only way of
/// moving a pinned sound within its own file or between files.
///
/// The controls are asked of the card's own layout rather than of anything this app draws here,
/// because the marks being pressed are ones the card's painter drew (see
/// `audio_preview::control_at`). The seek is the odd one out: it is taken where it landed, with
/// nothing captured and no drag following, since a bar on a card is a place to press rather than a
/// thing to be carried — the whole of the window is already the thing to be carried, and a press on
/// the rest of the card does that instead. The other three are held and clicked on the release, the
/// rule every caption button of this app's follows (see `pinned_audio_control_release`).
///
/// Nothing is *played* from here: the clock a card is drawn from and the player behind a sound this
/// app plays are the preview loop's, so the play/pause is left for it and the seek with it (see
/// `settle_pinned_audio_toggle` and `settle_pinned_audio_seek`).
pub(super) unsafe fn pinned_audio_control_press(hwnd: HWND, x: i32, y: i32) -> bool {
    // Asked of the pin's own three facts rather than of the media's kind, so that this procedure —
    // which the media's own lock can be held while, since the loop's audio block repaints the card
    // under it — never has to take that lock to know what the window is showing (see
    // `pin_shows_an_audio_card`). The pin's remembered options are taken in the same look,
    // because they are the options the card is drawn at — the press is answered against the
    // layout the card is drawn in, not the configuration's (see `pinned_audio_options`).
    let (shows, options) = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            Some((pin_shows_an_audio_card(pin), pinned_audio_options(pin)))
        })
        .unwrap_or((false, current_audio_options()));
    if !shows {
        return false;
    }

    // The card fills the pin's media box, because a card is its own size and is not framed into one
    // (see `PinFrame`), so the box is the width the row is laid out across. The point is taken in
    // the media's own coordinates, which is the frame the card is painted in (see `media_point`).
    let Some(content) = pinned_content() else {
        return false;
    };
    let Some((path, dpi)) = pinned_media_owner() else {
        return false;
    };
    let width = (content.2 - content.0).max(1) as u32;

    // A file that does not say how long it is is drawn with a block crossing its track rather than
    // a played part of it, and there is no second of such a file for a press to mean — so the *seek*
    // is refused and nothing else is. That is a change from what this used to do, and it is the
    // difference between a card whose whole row is dead and a card whose one dead control is the
    // seek: the buttons either side of it are the caption's own walk and the level this window is
    // playing at, and neither of them is a question about the length of a file.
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

/// What a release on a pinned sound's card's own controls does: a button is clicked where the
/// pointer is still on it, the same rule every caption button of this app's follows — and the seek
/// does nothing at all, because a seek was already taken where it was pressed.
///
/// The two ends of the walk are the caption's own walk rather than this card's: `PinCommand::
/// PreviousFile` and `PinCommand::NextFile` are what the caption's arrows ask for, so a step from
/// a button on the card and a step from a button on the caption are one walk and not two.
pub(super) unsafe fn pinned_audio_control_release(hwnd: HWND, x: i32, y: i32) -> bool {
    // No button of the card was held, so this arm has nothing to answer and nothing of the
    // pointer's to give back: the capture a press took belongs to the arm that armed it, and a
    // release here armed nothing (see `pinned_release`).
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
            // The player's own state — whether it is going — is the loop's, so this is a door
            // rather than a call (see `settle_pinned_audio_toggle`).
            CardControl::Play => ask_pin_audio_toggle(),
            CardControl::Previous => ask_pin(PinCommand::PreviousFile),
            CardControl::Next => ask_pin(PinCommand::NextFile),
            // The panel is over this app's own card rather than over a player's window, so raising
            // the pin's window for it is harmless rather than necessary (see `toggle_pin_volume`).
            CardControl::Volume => toggle_pin_volume(hwnd),
            CardControl::AlwaysOnTop => {
                super::pin_lifecycle::toggle_pin_always_on_top_from_the_pin();
            }
            // The two window buttons in the top margin act on the pin rather than on the sound,
            // and are the one way out of a pinned sound that does not ask for the keyboard: the
            // minimize shrinks the pin into the bubble it leaves, and the close ends the pin, the
            // player and the window together. Both are the pin's own commands, which the loop
            // answers the way it answers a caption button (see `pin_command_request`).
            CardControl::Minimize => ask_pin(PinCommand::Minimize),
            // The window handed to a process of its own, the caption's own button by another name:
            // a sound's card is a pin like any other, and this is the road that stops it being one
            // (see `pin_detach`).
            CardControl::Detach => super::pin_detach::detach_the_pinned_window(),
            CardControl::Close => ask_pin(PinCommand::Close),
            CardControl::Seek => {}
        }
    }

    render_layered_preview(hwnd);
    true
}

/// A release on a pinned window, answering whether it was the pin's to act on: the button a press
/// landed on is clicked if the pointer is still on it, and a drag — which is over wherever the
/// pointer left it — asks for the media to be laid out again at the box the window ended up with.
///
/// **An arm that declines does not touch the pointer, and only the arm that owns a press may give
/// it back.** `ReleaseCapture` answers this window procedure before the call returns, so a release
/// raised by an arm that has nothing to say would run `pin_capture_lost` before the caption's own
/// arm had read what the press armed — and that road drops the pressed button, the bar's aim and
/// the knob out from under the hand. Every button on a pinned window is a button that is pressed
/// and then released while some arm before it has nothing to answer, which is why an arm's own
/// refusal has to cost nothing at all. A press no arm owns is given back once, after every arm has
/// declined, by the procedure's last resort (see `release_pin_capture`).
pub(super) unsafe fn pinned_release(hwnd: HWND, x: i32, y: i32, window: &dyn PinWindow) -> bool {
    // A hand-off a press on the card's menu armed first: it is the one arm that raises another
    // program, so it is the one that must have the release rather than the window it raises (see
    // `pin_menu_hand_off_release`).
    if pin_menu_hand_off_release(hwnd) {
        return true;
    }
    // And a press the playlist band took: a drag of its height is over and the pointer given back,
    // and a press on a row is over with nothing left to do (see `pin_playlist::release`).
    if pin_playlist::release(hwnd) {
        return true;
    }

    // A drag of the volume knob first, which is a hand on the level rather than on anything else:
    // it is the one press on a pinned window that is let go of somewhere other than where it began
    // (see `pinned_volume_press`).
    if pinned_volume_release(hwnd, window) {
        return true;
    }

    // And a drag of the pace's knob, which is the same gesture on the other of the bar's two own
    // controls (see `pinned_fps_press`).
    if pinned_fps_release(hwnd, window) {
        return true;
    }

    // The transport bar next: a bar a press has taken hold of is the bar's pointer until it lets
    // go, whatever else is under it.
    if pinned_transport_release(hwnd, x, y, window) {
        return true;
    }

    // And then the four buttons a sound's card carries, which are the same rule and the same
    // order: a press that has taken hold of one is that button's until it lets go.
    if pinned_audio_control_release(hwnd, x, y) {
        return true;
    }

    // Only the button is taken here. The drag is not, because letting go of one is the same work
    // whichever end it is asked from, and `finish_pin_drag` is that work: a press that arrived as
    // a message ends here, and one read off the hook's published button state is ended by the
    // tick instead (see `settle_pinned_engine_drag`). A window's own press does not press a
    // caption button and drag the window at once, so the two are not in competition.
    // No pin at all is the tail's own answer rather than this gate's: `finish_pin_drag` below is
    // reached either way, and it lets the pointer go of a capture it cannot find a drag for.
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
                // The window handed to a process of its own, on the file it is showing and at the
                // box it is showing it in. It is done here rather than asked for as a command
                // because what it leaves behind is another process: the ask is a thread's own, and
                // the pin it came from is taken down by that process's first paint rather than by
                // this press (see `pin_detach`).
                pin_chrome::CaptionButton::Detach => super::pin_detach::detach_the_pinned_window(),
                // The document's mode turned over through its own menu's road: the pin is ended
                // and taken up again through a hover of its file in the other mode, with the
                // setting left standing (see `pin_bubble::switch_document_mode`).
                pin_chrome::CaptionButton::FullMode => super::pin_bubble::switch_document_mode(),
                // The file is in hand here and the Shell takes it as it stands, so this one
                // is asked for where it was pressed rather than written down for the loop
                // to pick up: nothing about opening a file is the loop's business.
                //
                // Except the pin's end, which is the loop's own: a preview window left on
                // screen is a window over the program the button was pressed to start, and
                // nothing the program does afterwards is any of this app's business. So both
                // buttons that open something hand the file over and then ask for the end,
                // with no question asked of when the opened thing is finished with (see
                // `show_open_with_dialog`).
                //
                // The end is asked for whatever came back, and that is a decision rather than
                // an oversight, because the arrangement it replaces is the one that read the
                // Shell's answer and kept the pin up on an error: a format with nothing
                // filed against it left a preview standing over a file the user was still
                // reading, and the list button's end had to be *detected* — a process
                // parented to the rundll32 running the dialog, and the file's own handler
                // read either side of it — which is a question about a window this app does
                // not own, on a thread it does not run, and can come back empty for a
                // cancelled dialog as readily as for a launch. So three things are given up
                // to have the one that matters: a cancelled list leaves no pin, a hand-off
                // that started nothing still takes the pin down, and nothing is left watching
                // a process. Each costs a hover to undo. What is not given up is a topmost
                // window sitting over the program the button exists to start.
                pin_chrome::CaptionButton::OpenWith => {
                    if let Some(path) = pinned_path() {
                        open_path_with_default_app(&path, hwnd);
                        note_pin_handed_off();
                        request_pin_end();
                    }
                }
                // The Shell's own list, the same way round: the file is in hand, the dialog
                // is the system's, and the pin comes down as the dialog goes up — carried
                // onto the pin's display on a thread of its own, so the list stands where
                // the pin stood rather than where the system centres it, and the press is
                // not held waiting for a window this app does not own (see
                // `carry_open_with_to`).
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

    // A resize applies the pointer's last place once more, because the release can arrive before the
    // move that carried that place was applied: the window is owed the box the hand actually let go
    // on, and `apply_pin_drag` reads the pointer itself and passes for one that has not shifted since
    // the last apply, so a drag that had already settled costs nothing here.
    if carried_drag().is_some_and(|drag| matches!(drag.action, PinDragAction::Resize(_))) {
        apply_pin_drag(hwnd);
    }

    finish_pin_drag(hwnd, window)
}
