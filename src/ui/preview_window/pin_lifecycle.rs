//! A pin's own lifetime: the state it is installed and ended from, what ends it, and the
//! window it stands in beside the player's.

use super::pin_trace::{self, note_pin_trace};
use super::*;

/// A pin was asked to come down, by the Explorer hook (previews were turned off, or the</path>
/// trigger key is holding them back), by the tray, or by the resumption of the machine
/// from sleep. What a pin *is* — a window and the media under it — belongs to the
/// preview loop, so this is a request rather than a take-down: the loop ends it on its
/// next tick, through the same path its own close button takes. It lives in `app::seam`
/// because the side that asks it is the other one, and this is the name it is written and
/// read by.
pub(super) use crate::app::seam::PIN_END_REQUESTED;

/// The card's menu was asked to come down, by the Explorer hook, because a press landed on a
/// window that is not the pin's own. The pin window is `WS_EX_NOACTIVATE` and holds no
/// capture, so a press on another window never reaches its procedure and the hook's poll is
/// the only side that sees it (see `requests::request_pin_menu_dismiss`). Only the menu goes:
/// the pin itself is left standing, and the loop takes the ask on its next tick. It lives in
/// `app::seam` for the reason `PIN_END_REQUESTED` does.
pub(super) use crate::app::seam::PIN_MENU_DISMISS_REQUESTED;

/// 1-frame non-blocking delay before hiding PREVIEW_HWND on hover->pin handoff so DWM commits
/// REAL_PIN_HWND + WS_CLIPCHILDREN strips before the backing surface disappears.
pub(super) const DEFERRED_PREVIEW_HIDE_DELAY: Duration = Duration::from_millis(FRAME_WAIT_MS);

#[derive(Clone, Copy)]
struct DeferredPreviewHide {
    hwnd: isize,
    deadline: Instant,
}

static DEFERRED_PREVIEW_HIDE: Mutex<Option<DeferredPreviewHide>> = Mutex::new(None);

pub(super) fn is_deferred_preview_hide_pending() -> bool {
    DEFERRED_PREVIEW_HIDE
        .lock()
        .ok()
        .is_some_and(|slot| slot.is_some())
}

pub(super) fn cancel_deferred_preview_hide() {
    if let Ok(mut slot) = DEFERRED_PREVIEW_HIDE.lock() {
        *slot = None;
    }
}

pub(super) fn flush_deferred_preview_hide() {
    let pending = DEFERRED_PREVIEW_HIDE
        .lock()
        .ok()
        .and_then(|mut slot| slot.take());
    if let Some(pending) = pending {
        if pending.hwnd != 0 {
            let _ = unsafe { ShowWindow(HWND(pending.hwnd as *mut _), SW_HIDE) };
            // The hover's surface is the pin's own window's business now: the preview is down
            // and stands in no window until a hover after the pin closes makes one again.
            forget_layered_surface(pending.hwnd);
        }
    }
}

pub(super) fn poll_deferred_preview_hide(now: Instant) -> bool {
    let due = DEFERRED_PREVIEW_HIDE
        .lock()
        .ok()
        .and_then(|mut slot| match *slot {
            Some(pending) if now >= pending.deadline => slot.take(),
            _ => None,
        });
    if let Some(pending) = due {
        if pending.hwnd != 0 {
            let _ = unsafe { ShowWindow(HWND(pending.hwnd as *mut _), SW_HIDE) };
            // The pin stands in its own window now (the hide is scheduled only for one), so the
            // hover's layered surface is not the pixels of anything on screen (see
            // `show_pinned_window` and `forget_layered_surface`).
            forget_layered_surface(pending.hwnd);
        }
        return true;
    }
    false
}

pub(super) fn deferred_preview_hide_remaining_ms(now: Instant) -> Option<u64> {
    let slot = DEFERRED_PREVIEW_HIDE.lock().ok()?;
    let pending = (*slot)?;
    let rem = pending.deadline.saturating_duration_since(now).as_millis();
    Some(rem.clamp(1, FRAME_WAIT_MS as u128) as u64)
}

/// Place PREVIEW_HWND directly behind `below` (dropping topmost if `below` is non-topmost)
/// and defer SW_HIDE by 1 frame (~16ms) with zero UI-thread blocking.
pub(super) unsafe fn schedule_deferred_preview_hide_at(preview: HWND, below: HWND, now: Instant) {
    if !below.is_invalid() && below != preview {
        let _ = SetWindowPos(
            preview,
            below,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    if let Ok(mut slot) = DEFERRED_PREVIEW_HIDE.lock() {
        *slot = Some(DeferredPreviewHide {
            hwnd: preview.0 as isize,
            deadline: now + DEFERRED_PREVIEW_HIDE_DELAY,
        });
    }
}

pub(super) unsafe fn schedule_deferred_preview_hide(preview: HWND, below: HWND) {
    schedule_deferred_preview_hide_at(preview, below, Instant::now());
}

/// Whether a `Hide` that would take the preview's window down belongs to a hover at all: a pin
/// standing in a window of its own is the window the user is looking at, and its own end is the
/// only road that takes it down. A `Hide` posted before the take-up can still be in the channel
/// when the pin is up, and honouring it there would clear the pin's media out from under it.
///
/// The same answer covers a pin collapsed into its bubble: the window is still the pin's, and a
/// hover's dismissal is still not its end.
pub(super) fn a_pin_owns_the_window_a_hide_would_take_down() -> bool {
    pinned() && pin_is_its_own_window()
}

/// The teardown a hover's `Hide` performs: the hover's window always goes, and the pin's own
/// holdings go with it only where no pin stands in a window of its own.
///
/// A pin drawn in the preview's window *is* the window this takes down, so the whole old teardown
/// stands for it. A pin standing in a window of its own is the window the user is looking at, and a
/// `Hide` posted before the take-up can still be in the channel when it is up: the hover goes, and
/// the pin's window, media, film path and host are left exactly where the take-up put them.
pub(super) unsafe fn take_the_hover_down(
    hwnd: HWND,
    current_video_path: &mut Option<PathBuf>,
    video_pos: &mut ScreenRegion,
) {
    let pin_owns_the_window = a_pin_owns_the_window_a_hide_would_take_down();
    note_pin_trace!(
        "hide pinned {} own {} skip_pin_teardown {} path {}",
        pinned() as u8,
        pin_is_its_own_window() as u8,
        pin_owns_the_window as u8,
        current_video_path.is_some() as u8,
    );

    // The hover's own window, its held pointer and the document the engine is playing all go with
    // it. A document's window is its own, so nothing else here takes it down.
    cancel_deferred_preview_hide();
    hover_chrome::dismiss_hover();
    // The persistent `Info Panel` belongs to the pin standing in its own window: a hide queued
    // for the hover is not the pin's end, so the panel stays on the screen with it rather than
    // being taken down and painted back up a tick later (see the late-hide road in the tests).
    if !pin_owns_the_window {
        pin_info_panel::hide();
    }
    let _ = unsafe { ShowWindow(hwnd, SW_HIDE) };
    if pin_owns_the_window {
        // A pin standing in its own window has just hidden the hover's: the surface under it
        // would otherwise be kept until the five-second idle release, which never runs while a
        // pin is on screen.
        forget_layered_surface(hwnd.0 as isize);
    } else {
        unsafe { pin_real_window::hide_real_pin_window() };
    }
    clear_pointer_hold();
    // **A page the pin is drawing is not the hover's to take down.** A hide posted before the
    // take-up can arrive while a pin of a document, a specimen or a page of HTML is already up in a
    // window of its own, and its band is that page: hiding it here is a pin standing on an empty
    // band for the rest of its life (see `take_up_pinned_window`, which installs the engine kind
    // before the own-window answer is read).
    if !(pin_owns_the_window && current_media_type().is_some_and(|kind| kind.is_engine())) {
        webview_preview::hide();
    }

    if pin_owns_the_window {
        return;
    }

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(ref mut media) = *current {
            media.cancel_background_work();
            stop_video_playback(media);
        }
        *current = None;
    }
    // **The hover's own record of the film goes with the hover, whether a model is kept warm or
    // not.** A warm model's replay is answered by `the_warm_model_holds` rather than by this path,
    // and a stale path left standing here would keep the away flush and the idle surface release
    // believing a player is still on screen (see `the_warm_model_holds` and `app::away_flush`).
    *current_video_path = None;
    *video_pos = (0, 0, 0, 0);

    // **A model kept warm is still where the hover left it**, so the loop goes on knowing which
    // file the warm picture is and the box it stands in: the next hover of that file is the
    // `should_start == false` replay rather than a launch of a second f3d, and a hover of anything
    // else sweeps the kept player as a stray (see `hover_film_host::keep_a_model_warm`).
    if hover_film_host::a_model_is_kept_warm() {
        // **And the kept picture comes off the screen with the hover that showed it.** A hover begun
        // at a warm model holds no media, so the take-down above stops nothing and has nothing to
        // hide the host for — the host is hidden by `keep_a_model_warm` only for a hover this app
        // launched (see `hover_film_host::the_warm_model_is_back`).
        hover_film_host::hide_the_hover_film_host();
        return;
    }

    unsafe { hover_film_host::take_down_the_hover_film_host() };
}

impl PinnedPreview {
    /// The box the window occupies: the media's own box with the caption above it and the transport
    /// bar below it — or the media's box itself, for a kind whose chrome is drawn over it, since a
    /// strip of chrome over a picture needs no room beside it.
    ///
    /// A pinned sound's card grows a playlist band under that box, and the band is the *window's*
    /// rather than the media's: what it adds is rows of window below the card, and the card's own
    /// box is what every one of its controls, its paint and its press are answered against (see
    /// `pin_playlist::pin_playlist_band`).
    pub(super) fn window_box(&self) -> ScreenRegion {
        let (left, top, right, bottom) = pinned_window_box_of(
            self.content,
            self.dpi,
            self.transport_bar,
            self.overlay,
            self.caption,
        );

        (left, top, right, bottom + pin_playlist::playlist_rows(self))
    }

    /// The size of the window, as the renderer and the hit tests want it.
    pub(super) fn window_size(&self) -> (i32, i32) {
        let window = self.window_box();
        ((window.2 - window.0).max(1), (window.3 - window.1).max(1))
    }

    /// Which edge or corner of the window a point is on, if it is on one: what a resize is begun
    /// by, and what the shape of the pointer is decided from (see `pin_resize_edge`, which is the
    /// question itself, asked of this pin's own geometry).
    pub(super) fn resize_edge(&self, x: i32, y: i32) -> Option<PinResize> {
        pin_resize_edge(self.window_size(), self.dpi, x, y)
    }
}

/// Which edge or corner of a window of this size a point is on, if it is on one.
///
/// Four bands, one to a side, and the corners where two of them meet taken first so that a
/// point in one is answered with the corner rather than with whichever side happens to be
/// asked about first. A corner's band is the wider of the two: it is the smallest target the
/// window has, and the top-right one is under the caption's buttons — which is the same
/// bargain Windows makes on a window whose frame is drawn for it.
///
/// It is a question about a size and a scale rather than about a pin, because two callers ask
/// it: the pinned window's own procedure, of a press that landed on it (see `pinned_press`),
/// and the loop, of a press that landed on the engine's window standing in the pin's media band
/// (see `pinned_engine_press_action`). One geometry answers both, so a press is answered the
/// same way whichever window it happened to reach.
pub(super) fn pin_resize_edge(size: (i32, i32), dpi: u32, x: i32, y: i32) -> Option<PinResize> {
    let (width, height) = size;
    // A point outside the window is on none of its edges: it is off the window altogether. The
    // edges are bands *inside* the box, and a point beyond one is a point a resize band would
    // otherwise claim — every outside point is past the left or right and top or bottom test by
    // arithmetic alone, so a press aimed at another window, or at a menu panel this window does
    // not contain, would begin a resize here instead of reaching what it was aimed at (see
    // `pinned_press_on`).
    if x < 0 || y < 0 || x >= width || y >= height {
        return None;
    }
    let border = logical_px(dpi, PIN_RESIZE_BORDER_PIXELS).max(2);
    let corner = border + logical_px(dpi, PIN_RESIZE_CORNER_EXTRA_PIXELS).max(1);

    // A window too small to tell its edges apart is not resized at all: every band would
    // overlap the others and a press would land on whichever was asked for first.
    if width <= corner + border || height <= corner + border {
        return None;
    }

    let mut edge = PinResize {
        left: x < border,
        top: y < border,
        right: x >= width - border,
        bottom: y >= height - border,
    };

    // A corner is the two bands that meet there, and its own is wider than either: a point
    // inside one is on both of the sides it is between, whether or not it is deep enough into
    // them to have been read as a side on its own.
    if y < corner {
        if x < corner {
            edge.left = true;
            edge.top = true;
        } else if x >= width - corner {
            edge.right = true;
            edge.top = true;
        }
    } else if y >= height - corner {
        if x < corner {
            edge.left = true;
            edge.bottom = true;
        } else if x >= width - corner {
            edge.right = true;
            edge.bottom = true;
        }
    }

    (edge.left || edge.top || edge.right || edge.bottom).then_some(edge)
}

/// A drag of a pinned window: where the pointer was when it began, the box the window had
/// then, and what the drag is doing with it.
#[derive(Clone, Copy)]
pub(super) struct PinDrag {
    pub(super) from: (i32, i32),
    pub(super) window: ScreenRegion,
    pub(super) action: PinDragAction,
    /// Whether the press that began this drag was delivered to this window as a message, or
    /// read from what the Explorer hook publishes about a press taken by the engine's window.
    ///
    /// It decides where the *end* of the drag is read from, and the distinction is the whole of
    /// it. A press this window was given brings its release with it, so a drag begun that way is
    /// ended by `pinned_release` and needs nothing else. A press read from the hook was taken by
    /// a window of somebody else's, and the release of a press somebody else took is that
    /// window's to answer: nothing guarantees it is ever delivered here, and a drag whose end is
    /// a message that never arrives is a drag that never ends (see `settle_pinned_engine_drag`).
    pub(super) delivered: bool,
    /// Where the pointer was when this drag was last carried out to, so that a drag carried on
    /// from the tick and a drag carried on from a pointer message are the same work asked twice
    /// rather than twice the work (see `apply_pin_drag`).
    pub(super) carried: (i32, i32),
}

#[derive(Clone, Copy)]
pub(super) enum PinDragAction {
    Move,
    Resize(PinResize),
    /// The picture inside the window moving rather than the window: what a press on the media of a
    /// picture the wheel has taken inside its window begins, and where the pan stood when it began —
    /// which is what the pointer's own travel is added to, so a drag is measured from where it began
    /// rather than accumulated move by move (see `PinZoom` and `apply_pin_drag`).
    Pan {
        from: (f32, f32),
    },
}

/// Which edges of a pinned window a resize is dragging.
///
/// A side is one of them set and a corner is two, so the two questions a drag asks of it — which
/// way the box grows, and which way the hand is facing — are asked of the flags rather than kept
/// beside them.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct PinResize {
    pub(super) left: bool,
    pub(super) top: bool,
    pub(super) right: bool,
    pub(super) bottom: bool,
}

impl PinResize {
    /// Whether the drag moves the window's width, which a left or a right edge does.
    pub(super) fn horizontal(self) -> bool {
        self.left || self.right
    }

    /// Whether the drag moves its height, which a top or a bottom edge does.
    pub(super) fn vertical(self) -> bool {
        self.top || self.bottom
    }
}

/// Which side of a display the one beside it is: the direction a pin's window is carried in (see
/// `PinCommand::MoveToDisplay`).
///
/// Two sides and no more, because the Shell's own chords are two: `Win`+`Shift`+`Left`/`Right`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum PinSide {
    Left,
    Right,
}

/// A command the chrome has asked for: a button that was clicked, a window that was dragged,
/// resized or double-clicked, or a collapse. The window procedure cannot do any of it — the media,
/// the player and the browser are the preview loop's — so it is written here and drained by the
/// loop.
///
/// Public because a key asks for the same two as a click does, and a key that walks a pin
/// arrives in the window procedure rather than being read on the hook thread (see
/// `pinned_key_command`).
///
/// One door, whichever side of the app the gesture came from.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum PinCommand {
    /// The file before the one pinned, in the order the folder it was taken up in is showing
    /// them. It goes through the loop like the rest, because the file it names is a walk of
    /// the folder and the loop is what owns the configuration the walk is read under (see
    /// `preview_window::pin_navigation`).
    ///
    /// **What a `Left` arrow asks for, and what it means is the file in the window's answer:**
    /// the page's caret where the pin holds one, and the walk where it does not (see
    /// `pin_command_request`). A chevron clicked over a pin of any kind wants the walk and
    /// nothing else, which is `PreviousFile`'s.
    Previous,
    /// The file after the one pinned, the same walk the other way, and the same question of the
    /// file in the window: what a `Right` arrow means is the page's caret a character on where the
    /// pin holds one.
    Next,
    /// The file before the one pinned, always: the walk the caption's chevrons, the menu's
    /// `Previous File` row, the collapse bubble's own and the taskbar thumbnail's button ask for.
    ///
    /// **A command of its own rather than `Previous`**, because a press on the chrome is the
    /// folder's whatever the pin holds: asked as `Previous`, a chevron over a pinned page of
    /// text would move the page's caret and never reach the walk (see `pin_command_request`).
    PreviousFile,
    /// The file after the one pinned, always, the same walk the other way.
    NextFile,
    Minimize,
    /// Collapse the pin into a place of the asker's own choosing, rather than into the one
    /// `Pin Mode → Minimize to` has it put: what a menu's `To Taskbar` row asks for, which says
    /// where the pin goes rather than where the next minimize would take it (see
    /// `collapse_pin_to`). The `To Bubble` row is the same collapse with a place of its own to
    /// stand in, and goes through `MinimizeToAt`.
    MinimizeTo(PinMinimizeTo),
    /// The same collapse, with the bubble centred on `point` on the screen rather than on the
    /// minimize button's own box: what a right-click menu's `To Bubble` row asks for, that row
    /// being a press at a place the hand chose rather than a button the layout drew (see
    /// `collapse_pin_to_at`).
    MinimizeToAt(PinMinimizeTo, (i32, i32)),
    Maximize,
    /// The window carried to the display beside the one it stands on, its own width and height kept to the
    /// pixel: what `Win`+`Shift`+`Left`/`Right` asks for while the pin is the window the user is in (see
    /// `key_input::pin_win_chord` and `carry_pinned_window_to_the_display_beside`).
    ///
    /// **It is a move and not a box.** A pinned window is placed from the box the pin remembers on every
    /// repaint, so a move the Shell made would be undone by the next frame; and a display with no room for
    /// the window refuses the move rather than pulling the window to fit, which is a size its media was
    /// never laid out at. A window that was maximized gives up the maximize exactly as one the hand moved
    /// does (see `pin_restore_box`).
    MoveToDisplay(PinSide),
    /// Put the window back to the size the scaling settings ask for the kind it is showing, in the
    /// middle of the screen it stands on: what the second press of a double-click asks for where
    /// the configuration has the size reset on. It is a box rather than a place — a media has to be
    /// laid out at its size rather than carried to it — so it goes through the loop like a maximize
    /// does (see `reset_pinned_size`).
    ResetSize,
    Close,
    /// The bubble a collapsed pin left was clicked: the window goes back up.
    Restore,
    /// The Shell brought a pin's window back on its own: a pin put away as a window is minimized rather
    /// than hidden, and the button that restores it belongs to the window rather than to this app, so no
    /// press of the app's arrives to ask for the pin (see `PinRestore::TheShell`, `the_pin_came_back`).
    /// The state follows the window — what a collapse parks is given back, and the pin stops answering as
    /// one that is away.
    CameBack,
    /// The pin key pressed while a pin is up — `Space` where it is the pin key, which is where it
    /// starts alongside the middle button.
    ///
    /// **What a second press of the shortcut means is the pin's own answer**: a pin already up is
    /// closed, the way `Esc` and the close button close it, and a pin collapsed into its bubble is
    /// brought back. A file with a Space shortcut of its own — a video's play/pause, a sound's
    /// hold, a document page's scroll — keeps the key while `Prioritize Shortcuts` is off, so the
    /// press is that shortcut instead (see `pin_command_request`).
    ///
    /// It is a command of its own rather than `Close` or `TogglePlayback` because the answer is the
    /// file's and the setting's rather than the key's, and it is read where both are known: the
    /// preview loop, which holds the media kind and the configuration.
    PinKey,
    /// Hold what is on screen where it stands, or set it going again: what a Space in a pinned
    /// sound or a pinned video is, and which of the two it is a question the file in the window
    /// answers rather than the key (see `pin_toggle_target`).
    ///
    /// It is the only pause a sound's card has — the transport bar is a video's, and a card is
    /// drawn with no buttons on it — and for a video it is that bar's own pause, asked by the
    /// keyboard rather than by a press on the bar (see `toggle_pinned_audio` and
    /// `toggle_pinned_playback`).
    TogglePlayback,
    /// The next subtitle track, wrapping within the file's own.
    ///
    /// It is a relaunch and not a key sent to the player, and the reason is the same as it is for
    /// a seek: the choice has to be *remembered*, because every relaunch — this one, a seek, a
    /// resize, a change of level — begins a player again, and a player begun without being told
    /// which track to show falls back on its own default. So the number is written down first and
    /// the relaunch is told it, which is what makes the choice this one makes survive the next
    /// three (see `next_subtitle` and `PinTransport::subtitle`).
    ///
    /// Refused for every kind but a video FFmpeg plays, because it is the only player this app
    /// begins again on its own and the only one whose track this app therefore has to know.
    NextSubtitle,
    /// Take a pinned page of text back a screenful — and, where the window holds no page, the
    /// previous file, which is what an up arrow has always meant to every other kind of pin.
    ///
    /// Which of the two it is, is the file in the window's answer rather than the key's, the way a
    /// Space is a hold of a video, a sound, or nothing at all (see `pin_command_request`). It is
    /// `Page Up` and no longer an arrow: the arrows are the page's caret's (see `CaretUp`).
    PageBack,
    /// The same, a screenful on, and the next file where there is no page to move.
    PageOn,
    /// Take a pinned page's caret one line up, and — where the window holds no page — the previous
    /// file, which is what an up arrow has always meant to every other kind of pin.
    ///
    /// **The two are one command rather than two.** A caret is the page's, and a folder is the
    /// pin's: which of the two an up arrow is is the file in the window's answer, asked where that
    /// file is known (see `pin_command_request`), so a pin of a picture still walks on the same key
    /// it always did and a pin of a page moves its caret instead.
    CaretUp,
    /// The same, a line down, and the next file where there is no page.
    CaretDown,
    /// The beginning of the page in the window, for a window that holds one, and the beginning of
    /// the pin's playlist for one that does not: what `Home` asks for (see `pin_command_request`).
    ///
    /// **The two are one command rather than two.** A caret is the page's, and a folder is the pin's:
    /// which of the two a `Home` is is the page's focus rather than the key's, and a window holding no
    /// page at all falls through to the walk the way it always does (see `text_caret::page_has_focus`).
    ///
    /// **The playlist's beginning is a jump and not a step.** A walk wraps, so the file *before* the
    /// first one is the last one and a `Home` answered as a step back would arrive at the end of the
    /// list it means the beginning of (see `jump_pinned_file`).
    PageTop,
    /// The last screenful of it, the same way — and the end of the pin's playlist where the page has
    /// not taken the key.
    PageBottom,

    /// Take a pinned page to the next place its own selection appears, and select it: what a
    /// reader does with a word they are looking for again (see `find_next`).
    ///
    /// Nothing at all to a pin that holds no page, or that holds one with nothing selected.
    FindNext,
    /// Play the row a sound's card has picked in its playlist band: what a `Return` in a pinned card
    /// asks for, which is the key a hand already inside a list answers it with.
    ///
    /// It is the row the hand has *picked* and never the one it is merely on, and it is nothing at all
    /// to a window with no band up or a band with no row picked — the file is named by a press or by
    /// the arrows, so a `Return` names nothing a hand has not asked for (see
    /// `pin_playlist::play_the_pick`).
    ///
    /// **And it is the road the open key takes when the band has no pick.** `Return` is the open
    /// key where the app starts (`pin_open_key`), so a `Return` with nothing picked falls through
    /// in its own arm to handing the file in the window over — one key, two answers, and the pick
    /// wins because a hand inside a list is asking about the list (see `pin_command_request`).
    PlayRow,
    /// Hand the file the pin is showing to the program filed for it, and ask for the pin's end:
    /// what the open key (`pin_open_key`) asks for in a focused pin, asked by the window procedure
    /// and answered where the file is handed over elsewhere (see `open_the_pinned_file`).
    ///
    /// The end goes with the hand-over the way the caption's own button takes it — a preview over
    /// the program it just started is in the way of it — and a window of its own spends that ask
    /// without acting on it, so a detached window stays up over the program it opened its file in
    /// (see `request_pin_end`).
    OpenWithDefaultApp,
}

// The commands the window procedure has left for the preview loop are a field of the pin's own
// state, beside the window they are about (see `pin_window::ask_pin` and
// `pin_window::take_pin_commands`).

/// The answer the pin's gates give when another thread's panic left the configuration lock
/// poisoned: they stay open rather than silently disarming, and every gate wrapper asks through
/// this one helper so no road reads a different policy from another.
fn a_pin_gate_answers_true(read: impl FnOnce(&AppConfig) -> bool) -> bool {
    CONFIG.lock().map(|config| read(&config)).unwrap_or(true)
}

/// Whether the pin key is watched, as the configuration has it.
///
/// This is the machinery's answer — the persisted pin gate on its own — and the roads that keep
/// a hovered film in its host or take a detachee's word for it ask this one. Whether a press
/// may *raise* a pin is the invocation gate beside it (`pin_invocation_allowed`): the mode and
/// this gate together. The distinction is the whole of the solo modes: their machinery is the
/// both-modes machinery, only the raising of anything is refused.
pub fn pin_enabled() -> bool {
    a_pin_gate_answers_true(|config| config.pin_enabled)
}

/// Whether the pin key may raise a pin: the mode allows one and the pin gate is on.
///
/// The invocation gate, asked where a press is answered and where a standing pin is ended for
/// the gate having closed — never by the machinery that serves a pin or a hover already up
/// (see `pin_enabled`).
pub(super) fn pin_invocation_allowed() -> bool {
    a_pin_gate_answers_true(|config| config.pin_gate_allows())
}

/// Whether the pin key may raise a pin with nothing on screen to promote it from: the cold
/// press, and the cold fallback an owed promotion lands on when its hover never settles.
///
/// `HoverPromotion` refuses both — there the press is answered only by a hover already alive
/// (settled, or promoted the moment it settles under an owed press), and a press with nothing
/// on screen pins nothing. Every other mode that watches the pin key at all allows the cold
/// road as it always did.
pub(super) fn cold_pin_invocation_allowed() -> bool {
    a_pin_gate_answers_true(|config| config.cold_pin_gate_allows())
}

/// Which of `Pin Mode → Shortcuts`' three radio answers is in force: `Global Mode`,
/// `Explorer Only` or `In-Focus Only` (see `PinShortcutsMode`). Read at the press, so moving the
/// answer under a pin that is up costs nothing and changes what its next press does.
pub(super) fn pin_shortcuts_mode() -> PinShortcutsMode {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_mode_in_force())
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_MODE)
}

/// Whether the pin mode shortcut is in `Global Mode`, as `Pin Mode → Shortcuts → Global Mode`
/// has it.
///
/// Off where the app starts, because `In-Focus Only` is the default mode; on, pressing the pin
/// key again closes a standing pin — or brings a bubble back — from wherever the user is working,
/// in `Pin Mode Only` and in `Both Mode` alike (see `pin_key_closes_the_pin` and
/// `pin_key_restores_bubble`).
#[allow(dead_code)]
pub(super) fn pin_shortcuts_global_mode() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_mode_in_force() == PinShortcutsMode::Global)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE)
}

/// Whether the pin mode shortcut is in `Explorer Only` (see
/// `DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY`): the pin key answers a focused pin as always and an
/// unfocused pin only while Explorer or another supported file listing is in the foreground.
#[allow(dead_code)]
pub(super) fn pin_shortcuts_explorer_only() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_mode_in_force() == PinShortcutsMode::ExplorerOnly)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY)
}

/// Whether the pin mode shortcut is in `In-Focus Only`, the default mode (see
/// `DEFAULT_PIN_SHORTCUTS_MODE`): the pin key answers a standing pin only while the pin itself
/// holds the keyboard, while the bubble holds it, or while a supported listing is in front and
/// the pin follows an item focused in its file view (`Update Preview → Follow Selection`).
#[allow(dead_code)]
pub(super) fn pin_shortcuts_in_focus_only() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_mode_in_force() == PinShortcutsMode::InFocusOnly)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_MODE == PinShortcutsMode::InFocusOnly)
}

/// Whether the current `Shortcuts` mode also answers a pin whose `Always on Top` row is on, as
/// `Pin Mode → Shortcuts → Affect Always On Top` has it.
///
/// On where the app starts, so an always-on-top pin is answered like any other pin while it does
/// not hold the keyboard (see `shortcut_reaches_the_pin`).
pub(super) fn pin_shortcuts_global_mode_affect_always_on_top() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_global_mode_affect_always_on_top)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP)
}

/// Whether the pin shortcut mode reaches a pin that does not hold the keyboard: in `Global Mode`
/// from anywhere, in `Explorer Only` while Explorer or another supported listing is in front,
/// and in `In-Focus Only` while a supported listing is in front, the pin follows its focused
/// item (`Update Preview → Follow Selection`), and that item is in the listing's file view rather
/// than its chrome — no toolbar button, navigation pane, address bar, search box, title bar or
/// empty folder counts (`listing_item_focused`) — with a detached window immune to all three
/// and an always-on-top pin reached only where `Affect Always On Top` says so.
pub(super) fn shortcut_reaches_the_pin(
    mode: PinShortcutsMode,
    explorer_focused: bool,
    follow_selection: bool,
    listing_item_focused: bool,
    detached: bool,
    always_on_top: bool,
    affect_always_on_top: bool,
) -> bool {
    let mode_reaches = match mode {
        PinShortcutsMode::Global => true,
        PinShortcutsMode::ExplorerOnly => explorer_focused,
        PinShortcutsMode::InFocusOnly => {
            explorer_focused && follow_selection && listing_item_focused
        }
    };
    global_mode_reaches_the_pin(mode_reaches, detached, always_on_top, affect_always_on_top)
}

/// Whether `Global Mode` reaches a pin that does not hold the keyboard, from the setting and the
/// two facts that bound it: a detached window is immune to global mode, and an always-on-top pin
/// is reached only where `Affect Always On Top` says so.
///
/// The rule is the whole of both immunities: the shortcut mode is the only reach the pin key has
/// beyond the focused pin, so a press it refuses does nothing to the window at all — the same
/// answer a focused pin's own key table gives for a key it does not claim.
pub(super) fn global_mode_reaches_the_pin(
    global_mode: bool,
    detached: bool,
    always_on_top: bool,
    affect_always_on_top: bool,
) -> bool {
    global_mode && !detached && (!always_on_top || affect_always_on_top)
}

/// What a pin that is up does when it loses focus or the user works elsewhere, as
/// `Pin Mode → Out of Focus` has it: nothing where the app starts, so a pin the user clicked
/// away from is left standing as it always has, or close where the setting says so.
///
/// It is read on the tick that sees the focus gone or an outside press counted, so moving the row
/// under a pin that is up changes what its next focus loss or outside press does — one that has
/// already happened is not replayed against the change (see `a_pin_lost_the_focus` and
/// `a_press_elsewhere_closes_the_pin`).
pub(super) fn pin_out_of_focus() -> PinOutOfFocus {
    CONFIG
        .lock()
        .map(|config| config.pin_out_of_focus)
        .unwrap_or(DEFAULT_PIN_OUT_OF_FOCUS)
}

/// Whether `Out of Focus → Close` also closes a pin whose `Always on Top` row is on, as
/// `Pin Mode → Out of Focus → Affect Always On Top` has it.
///
/// Off where the app starts, so an always-on-top pin is left standing when it loses focus until
/// the row beneath `Close` is ticked (see `a_pin_may_close_out_of_focus`).
pub(super) fn pin_out_of_focus_affect_always_on_top() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_out_of_focus_affect_always_on_top)
        .unwrap_or(DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP)
}

/// Whether `Out of Focus → Close` reaches a pin at all, from the setting and the two facts that
/// bound it: a detached window is never closed by it, and an always-on-top pin is closed only
/// where `Affect Always On Top` says so.
pub(super) fn a_pin_may_close_out_of_focus(
    close_when_out_of_focus: bool,
    detached: bool,
    always_on_top: bool,
    affect_always_on_top: bool,
) -> bool {
    close_when_out_of_focus && !detached && (!always_on_top || affect_always_on_top)
}

/// Whether a normal pin that is up should be closed now because it has just lost the focus it
/// held: `Out of Focus → Close` reaching this pin (`reaches_the_pin`, see
/// `a_pin_may_close_out_of_focus`), a pin that is up and not collapsed, and a focus the last
/// tick saw that this one does not.
///
/// **It is the loss that closes a pin, not the state of not holding focus.** A pin is taken up
/// with the hand still in the listing (see `pin_set_focusable`), so the window it stands in is
/// not the foreground one until the hand presses it; asking "is the pin focused now" alone
/// would take every pin down the tick it was put up. The tick before this one is what must
/// have seen the pin in front (`was_in_focus`), and this one sees it behind. A collapsed pin
/// is left alone — its minimize is the user putting it away on purpose — and a detached window
/// is a window of its own the setting does not reach.
///
/// **A foreground that never moved off the pin is not a focus loss.** A pin taken up unfocused
/// keeps `was_in_focus` false until a tick sees it in front; the press that lands elsewhere — in
/// the Explorer listing behind it, on another program or on the desktop — is the other answer,
/// and one a pin that never held the focus still gets (see `a_press_elsewhere_closes_the_pin`).
pub(super) fn a_pin_lost_the_focus(
    reaches_the_pin: bool,
    pinned: bool,
    collapsed: bool,
    was_in_focus: bool,
    is_in_focus: bool,
) -> bool {
    reaches_the_pin && pinned && !collapsed && was_in_focus && !is_in_focus
}

/// Whether a normal pin that is up should be closed now because a press landed outside every
/// window of ours: `Out of Focus → Close` reaching this pin (`reaches_the_pin`, see
/// `a_pin_may_close_out_of_focus`), a pin that is up and not collapsed, and a press counted since
/// the pin was last looked at.
///
/// **It is not the focus the pin has just lost that this answers, but the user working
/// somewhere else.** A pin is taken up with the hand still in the listing (see
/// `pin_set_focusable`) and may never have been clicked into at all, so moving the foreground off
/// it is nothing it can have lost; a click on another item or toolbar in Explorer, on another
/// program or on the desktop is still the user leaving the pin, and it closes the pin under
/// `Close` exactly as a click away from a focused pin does (see `presses_elsewhere` and
/// `a_pin_lost_the_focus`). A collapsed pin is left alone — its minimize is the user putting it
/// away on purpose — and a detached window or an always-on-top pin its `Affect Always On Top`
/// row does not reach is refused by `reaches_the_pin`.
///
/// It is read beside `a_pin_lost_the_focus`: either answer closes the pin by the same road.
pub(super) fn a_press_elsewhere_closes_the_pin(
    reaches_the_pin: bool,
    pinned: bool,
    collapsed: bool,
    pressed_elsewhere: bool,
) -> bool {
    reaches_the_pin && pinned && !collapsed && pressed_elsewhere
}

/// Whether the pin mode shortcut wins over a Space shortcut the file on screen has, as
/// `Pin Mode → Shortcuts → Prioritize Shortcuts` has it.
///
/// Off where the app starts, so a video's pause, a sound's hold and a document page's own Space
/// stay the key's; on, pressing the pin key closes the pin instead and those conflicting shortcuts
/// are disabled (see `a_space_shortcut_is_in_charge_of`, `pin_key_closes_the_pin` and
/// `key_input`'s document-window branch). It is read at the press, by the loop and by the hook's
/// own atomic copy alike.
pub(super) fn pin_shortcuts_prioritize() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_shortcuts_prioritize)
        .unwrap_or(DEFAULT_PIN_SHORTCUTS_PRIORITIZE)
}

/// Whether a pinned window stays always on top of other windows, as the configuration has it
/// for this window: a detached window with `Shared Across Windows` off keeps the answer it was
/// detached with, and every other window follows the setting.
pub(crate) fn pin_always_on_top_for(config: &crate::config::config::AppConfig) -> bool {
    if crate::app::detach::is_detached() && !config.pin_always_on_top_affect_detached_window {
        if let Some(local) = crate::app::detach::detached_always_on_top() {
            return local;
        }
    }
    config.pin_always_on_top
}

/// Whether a pinned window stays always on top of other windows, as the configuration has it.
pub fn pin_always_on_top() -> bool {
    CONFIG
        .lock()
        .map(|config| pin_always_on_top_for(&config))
        .unwrap_or_else(|_| {
            if crate::app::detach::is_detached() {
                crate::app::detach::detached_always_on_top().unwrap_or(DEFAULT_PIN_ALWAYS_ON_TOP)
            } else {
                DEFAULT_PIN_ALWAYS_ON_TOP
            }
        })
}

/// Whether `Always on Top` reaches a detached window as well as a normal pin, from
/// `Pin Mode → Always on Top → Shared Across Windows`.
pub(crate) fn pin_always_on_top_affects_detached() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_always_on_top_affect_detached_window)
        .unwrap_or(DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW)
}

/// Toggle `Always on Top` from the pin's own caption button or a sound card's button.
///
/// A detached window with `Shared Across Windows` off moves only its own answer and asks its
/// own loop for a repaint: the setting is the tray's, and a window of its own is not one the
/// tray's pin rows reach. Everywhere else the toggle travels to the tray as it always has.
pub(super) fn toggle_pin_always_on_top_from_the_pin() {
    if crate::app::detach::is_detached() && !pin_always_on_top_affects_detached() {
        crate::app::detach::remember_the_detached_windows_always_on_top(!pin_always_on_top());
        refresh_pin();
        return;
    }
    crate::app::seam::send_tray(crate::app::seam::TrayMessage::TogglePinAlwaysOnTop);
}

/// Whether a plain right-click navigates a pin and `Ctrl`+right-click asks for its menu, as
/// the configuration has it (see `Pin Mode -> QoL`).
pub(super) fn pin_ctrl_right_click_menu() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_ctrl_right_click_menu)
        .unwrap_or(DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU)
}

/// Whether the pin's window belongs in the topmost band: the band `Always On Top` asks for, and
/// the band it keeps while it follows the listing the user is working in.
///
/// **The two are one answer for every road that asks it, and neither is a record of what the window
/// last had.** A pin that is not Always On Top is an ordinary window: Windows raises the window a click
/// activated, and that window is then in front of the pin, which is the whole of what "not on top"
/// means on this desktop. This app used to keep a record of a pin that "owed the front" so a preview it
/// had just updated stayed over the listing, and every release rule that record needed was one more way
/// to get it wrong — a pin still holding the topmost band after a resize, a restore, or `Win+D` is a
/// window over every program the user works in, with the setting that says it must not be. What is kept
/// now is not a record either: it is the settings and the window in front, asked every time (see
/// `pin_holds_the_band_to_follow`).
///
/// The band that is the setting's is the setting's. What this app asks for on the user's own press is a
/// raise within the ordinary band for a pin that follows nothing, and it asks for it one press at a
/// time (see `put_pin_at_the_front`).
pub(crate) fn pin_holds_the_front() -> bool {
    pinned() && (pin_always_on_top() || PIN_FOLLOWING_BAND.load(Ordering::SeqCst))
}

/// Whether a pin that is up may hold the front: a pin that is up and not collapsed, whose
/// `Always On Top` and `Move To Top` rows do not already answer for its band. One gate for the
/// arrival's band hold and the front a take-up, a pick and a restore owe (see
/// `hold_the_band_for_the_arrival` and `arm_pin_to_the_front`).
pub(super) fn a_pin_may_hold_the_front(
    pinned: bool,
    always_on_top: bool,
    collapsed: bool,
    move_to_top: bool,
) -> bool {
    pinned && !always_on_top && !collapsed && move_to_top
}

/// Take the topmost band for a pin that is arriving, before the window showing it is put up.
///
/// **An arriving pin's first show places its window in the band `band_place` names.** A hold taken
/// after that show is a first frame placed in the ordinary band — the cold pin's stand-in appears
/// under the listing the press was made in and is raised only once the show has returned — so the
/// hold is taken here, ahead of the show, and `show_pinned_window` keeps the band it holds rather
/// than giving it back on the appearance (see `note_the_pin_arrived`, `PIN_BAND_HELD` and
/// `keep_pin_at_the_front`).
///
/// The hold is the same one a pick's press takes, and the same debt gives it back: nothing is held
/// for a pin that is `Always On Top`, collapsed, or whose `Move To Top` row is off, which is the
/// gate `a_pin_may_hold_the_front` asks here and in `arm_pin_to_the_front`.
pub(super) fn hold_the_band_for_the_arrival() {
    if !a_pin_may_hold_the_front(
        pinned(),
        pin_always_on_top(),
        pin_is_collapsed(),
        pin_update_move_to_top(),
    ) {
        return;
    }

    PIN_BAND_HELD.store(true, Ordering::SeqCst);
}

/// Whether the pin is following the listing it was picked in: `Pin Mode → Update Preview` on, its
/// `Move To Top` row on, and a pin that is up rather than collapsed into its bubble (see
/// `pin_update_enabled` and `pin_update_move_to_top`).
///
/// **Asked without the band, because the two are different questions.** A pin can follow a listing
/// while the user has gone to another program, and it is the one set of settings that says whether
/// a press in that listing is a file the pin should be shown (see
/// `app::seam::PIN_FOLLOWS_THE_LISTING`, which the press road asks for the same reason).
fn pin_follows_the_listing() -> bool {
    a_pin_follows_a_listing(
        pin_always_on_top(),
        pin_update_enabled(),
        pin_update_move_to_top(),
    )
}

/// The three settings of the question above, handed in rather than read: `Always On Top` off,
/// `Pin Mode → Update Preview` on and its `Move To Top` row on (see `pin_follows_the_listing`).
///
/// **A pin that is Always On Top never answers this**, though it holds a band all the same: that band
/// is the setting's, and a flag saying this app keeps it for a listing would leave the tick with a
/// band to give back that was never taken for a listing.
pub(super) fn a_pin_follows_a_listing(
    always_on_top: bool,
    updates: bool,
    move_to_top: bool,
) -> bool {
    !always_on_top && updates && move_to_top
}

/// Whether the window the user is in is one a pin may stand over: the pin itself, another window of
/// this app's (its menu, its film, its page, the bubble), a listing the file was picked in — Explorer's
/// folder window, a dialog, Everything's results, a Q-Dir pane — or the desktop.
///
/// **Everything is a listing here, and that is the whole point of the question.** The band a press's
/// grace and a step take is written down for a click that is about to land, and this is the same
/// answer read off the desktop: while the user is working in a listing the pin follows, the window
/// under their hands cannot be put over it.
fn the_pin_may_stand_over_the_front() -> bool {
    let front = unsafe { GetForegroundWindow() };

    front.is_invalid()
        || front == pinned_window()
        || unsafe { foreground_is_ours(front) }
        || unsafe { foreground_is_the_desktop(front) }
        || crate::shell::explorer_hook::the_front_is_a_listing()
}

/// Whether the pin holds the topmost band for **following the listing** rather than for the setting:
/// the band that keeps a popup or an activation from a listing off a pin the user is working with.
///
/// **An ordinary pin cannot be kept in front of its own listing, and only the band can do it.** The
/// click that picks a file activates that listing — a window put over every ordinary one — and
/// Everything draws a `tooltips_class32` popup in the topmost band over the *text* of a result row
/// with no delay at all, both of which land on a tick after the press this app read. A pin that is
/// not Always On Top was therefore put behind the listing, or behind its tooltip, for the length of
/// one click and raised again by the pick: the flash the user reported twice, which only the mouse
/// had because a key activates nothing (see `band_place` and `raise_pinned_preview`).
///
/// **It is held only while the user is still there, and the tick is what gives it back.** The band is a
/// window over every program on the desktop, and with `Always On Top` off that is the one thing a pin
/// must never be: the answer here is asked at the raise, written down in `PIN_FOLLOWING_BAND`, and asked
/// again on every tick — the tick a it stops being true is the tick the pin goes back behind the
/// program the user moved to (see `settle_the_following_band`).
pub(super) fn pin_holds_the_band_to_follow() -> bool {
    pinned()
        && a_following_pin_holds_the_band(
            pin_is_collapsed(),
            pin_follows_the_listing(),
            the_pin_may_stand_over_the_front(),
        )
}

/// The rule above with every fact it is made of handed in: a pin that is up rather than collapsed into
/// its bubble, one that follows a listing, and a window in front the pin may stand over (see
/// `pin_holds_the_band_to_follow`, `a_pin_follows_a_listing` and `the_pin_may_stand_over_the_front`).
///
/// Handed in rather than read because the window in front is not a test process's to choose, and the
/// rule is the half of this a test can hold: the three settings and the place the user is in.
pub(super) fn a_following_pin_holds_the_band(
    collapsed: bool,
    follows_a_listing: bool,
    front_is_one_it_may_cover: bool,
) -> bool {
    !collapsed && follows_a_listing && front_is_one_it_may_cover
}

/// Whether the pin keeps the topmost band for following a listing, as the last tick decided it: taken
/// where a raise was made with the user in that listing, and given back by the tick that finds the user
/// somewhere else (see `pin_holds_the_band_to_follow` and `settle_the_following_band`).
///
/// **It is a flag and not one more question asked of the window in front**, for the reason `PIN_BAND_HELD`
/// is one: every placement of the pin's window between the press and the next tick asks the band, and a
/// question answered off the desktop at that moment says what the click that is still on its way will
/// change a moment later — the listing's activation, which is exactly what the band is held against.
pub(super) static PIN_FOLLOWING_BAND: AtomicBool = AtomicBool::new(false);

/// The band a pin keeps for the listing it follows, taken by the raise that answered a press or a
/// pick in that listing and given back by the tick that finds the user somewhere else (see
/// `settle_the_following_band`).
///
/// **Nothing of it outlives the pin.** A flag left set after a pin ends is a band the next pin would
/// hold before anything decided it should, and a pin put back up over a program the user chose is the
/// one thing `Always On Top` off must never mean.
pub(super) fn forget_the_following_band() {
    PIN_FOLLOWING_BAND.store(false, Ordering::SeqCst);
}

/// Take the band for the listing the user is in, or give it back: what the tick asks once, before
/// anything else about the pin's place, and what a raise asks at the moment it raises.
///
/// **The raise is where it is taken, and the tick is where it is given back.** A press or a pick arrives
/// while the user is in the listing the pin follows, and the activation that click ends in — or the popup
/// Everything draws over the text of a row — is a window that reaches the desktop *after* this app has
/// answered, so the band is taken there and stays taken across it.
///
/// **What ends it is the press's own clock, and not the listing the user is still in.** The band belongs
/// to the press that took it: it is held across the answer that click is owed and no longer, which is the
/// same `band_until` every other demotion asks (`the_band_is_nobodys`). A band held for as long as the
/// user works in a listing is a pin with `Always On Top` off standing over the program it is meant to go
/// behind — a click in Explorer, Everything or a dialog that names no file could not put it there, because
/// the lowering road asked `pin_holds_the_front` and this flag answered yes (see `lower_pinned_preview`).
///
/// Where the user is by the time the band goes back is the placement's question, not the flag's: the pin is
/// put behind the program the user moved to, and left in the front of the ordinary band while the listing it
/// follows is still the one they are in — where a pin with the setting off belongs, and from where a press
/// that names no file is what takes it behind (see `pin_holds_the_band_to_follow`, `band_place` and
/// `give_the_band_back`).
pub(super) unsafe fn settle_the_following_band(debt: Option<PinFrontOwed>, now: Instant) {
    if !pinned() {
        PIN_FOLLOWING_BAND.store(false, Ordering::SeqCst);
        return;
    }

    // **A press still being answered is what holds the band, and nothing else is.** The listing in front
    // is what makes the hold worth taking; the debt is what bounds it.
    if !crate::app::detach::is_detached()
        && pin_holds_the_band_to_follow()
        && !the_band_is_nobodys(debt, now)
    {
        PIN_FOLLOWING_BAND.store(true, Ordering::SeqCst);
        return;
    }

    if !PIN_FOLLOWING_BAND.swap(false, Ordering::SeqCst) {
        return;
    }

    // Nothing of the band is given back where no window of the pin stands in it, and none where the
    // setting owns it.
    if pin_always_on_top() || pin_is_collapsed() {
        return;
    }

    // Safety: the pin's own window, placed in the ordinary band and behind the window the user is in.
    let hwnd = pinned_window();
    if hwnd.is_invalid() || !unsafe { window_holds_the_topmost_band(hwnd) } {
        return;
    }

    let front = unsafe { GetForegroundWindow() };
    let place = if front.is_invalid()
        || front == hwnd
        || unsafe { foreground_is_ours(front) }
        || unsafe { foreground_is_the_desktop(front) }
        // **A listing the pin follows is no window to be put behind.** The pin is meant to stand beside
        // it while the user works in it, and the road that takes it behind that listing is the press that
        // named no file rather than the clock running out on the press that did (see
        // `lower_pinned_preview`). Put behind it here, a pin just picked is a pin that vanishes a quarter
        // of a second after it appears.
        || crate::shell::explorer_hook::the_front_is_a_listing()
    {
        HWND::default()
    } else {
        front
    };

    if pin_trace::wanted() {
        note_pin_trace!(
            "following ended: the band goes to {}",
            pin_trace::a_window_description(place)
        );
    }

    // The band goes back for every kind of pin: a window of its own is put behind the window the user
    // is in, and the kinds still standing in the preview's window have no band of their own to be
    // placed in but this one — what they owe is the ordinary band and the place they already hold in
    // it (see `give_the_band_back` and `band_place`).
    unsafe {
        pin_film_host::place_the_pin_in_the_band(hwnd, HWND_NOTOPMOST);
        give_the_band_back(hwnd, place);
    }
}

/// The band a window of this app's is placed in when it is placed for reasons of its own — a
/// spinner drawn into it, a box re-asserted under a hand, a window put back on the screen: the
/// topmost one for a hover, and for a pin that is Always On Top, holds a band a pick's press took, or
/// owes the front; the ordinary one for a pin that owes neither.
///
/// **Every placement is this question rather than a band of its own.** Placed any other way, a pin
/// with `Always On Top` off was put in the topmost band by a resize or a spinner and stayed there:
/// the band's own flag was never set by those roads, so nothing that gives the band back knew to
/// look, and the window stood over every program the user worked in until a press happened to raise
/// it — the one road that takes the band off a window (see `pin_holds_the_front` and
/// `lower_pinned_preview`). The band is a decision, and a window is placed in the one the decision
/// names.
///
/// **A held band is asked here too, and it is the road that mattered most.** A pick is installed in the
/// pin's window between the press and the click, and that install places the window: answered from the
/// setting alone, every pick put its own window back in the ordinary band a few milliseconds before the
/// click was activated over it, which is the band given back ahead of its clock (see `PIN_BAND_HELD`).
///
/// **And a step between two films holds it the same way** (see `PIN_STEP_BAND_HELD`): the outgoing
/// picture stands on the pin while the incoming player opens its file, and a placement answered from
/// the setting alone would put the pin behind the program the user stepped from for that whole wait.
pub(crate) fn band_place() -> HWND {
    if pin_holds_the_front()
        || !pinned()
        || PIN_BAND_HELD.load(Ordering::SeqCst)
        || PIN_STEP_BAND_HELD.load(Ordering::SeqCst)
    {
        HWND_TOPMOST
    } else {
        HWND_NOTOPMOST
    }
}

/// Put the pin that is on the screen in the band the setting now names, on every window of it.
///
/// **The row that changes the setting is a placement**, because a pin already up is a window the user
/// is looking at: `Pin Mode → Always On Top` turned on under a pin that was taken up with it off is a
/// window that has to be put in the topmost band, and turned off is one that has to be taken out of
/// it. What it is asked of is the pair rather than of this app's preview window — a pin that stands in
/// a window of its own has put the preview down, and a film's host is the window that holds the pair's
/// band — so the answer is the one every other placement asks (see `band_place` and
/// `pin_film_host::place_the_pin_in_the_band`).
///
/// **The ordinary band is taken and given back rather than asked for once, where the pin does not hold
/// the foreground.** A window demoted from the topmost band is put just under the foreground window, so
/// one `HWND_NOTOPMOST` leaves the pin behind the listing the user is working in — the same wall a press
/// and a pick meet, and the same road over it (see `take_the_band_and_give_it_back`). The topmost band is
/// one call, which is already the front of it.
///
/// It is a function rather than three lines in the loop for the reason the rows of a menu are: the
/// loop cannot be asked what it did, and this is a rule about a band that a test can.
pub(super) unsafe fn place_the_pin_where_the_setting_names() {
    let hwnd = pinned_window();
    let band = band_place();
    note_pin_trace!(
        "setting names {:?}: pin {} caret in {} holds-band {}",
        band,
        pin_trace::window_name(hwnd),
        pin_trace::window_name(unsafe { GetForegroundWindow() }),
        unsafe { window_holds_the_topmost_band(hwnd) } as u8,
    );
    if band == HWND_NOTOPMOST && !hwnd.is_invalid() && unsafe { GetForegroundWindow() } != hwnd {
        unsafe { take_the_band_and_give_it_back(hwnd, "the setting named the ordinary band") };
    } else {
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, band) };
    }
}

/// Leave a pin whose setting has just been turned off where the user's own click put it: the front of
/// the ordinary band.
///
/// **The click that turns `Always On Top` off is a click on the pin, and every part of answering it
/// moves the caret.** The setting's own band change is one placement, and the Shell's button bit is
/// another: a visible window's bit is re-read only by a hide and a re-show, and a hidden window hands
/// the caret to the window next in the z-order — which the pin's own `WM_ACTIVATE` answer gives the
/// listing for good (see `pin_real_window::set_the_pin_window_appwindow` and `pin_release_focus`).
/// The listing raised over a pin that has just left the topmost band is the sound card vanishing
/// behind Explorer on the very button the user pressed.
///
/// So the place is settled **after** that road rather than before it, and only where the window the
/// pin is behind is one it belongs over: the listing it was picked in, the pin itself, or the desktop.
/// Anywhere else the user has taken the caret with their own click, and a raise there is the pin over
/// a program they chose (see `pin_holds_the_front` and `where_the_band_goes_back`). The raise is the
/// one every press already takes, so a pin that is already in front is left exactly where it is.
pub(super) unsafe fn settle_the_pin_after_the_setting_moved() {
    if !pinned() || pin_always_on_top() || pin_is_collapsed() {
        return;
    }
    let hwnd = pinned_window();
    if hwnd.is_invalid() {
        return;
    }

    let front = unsafe { GetForegroundWindow() };
    let the_front_is_where_the_pin_stands = front == hwnd
        || crate::shell::explorer_hook::the_front_is_a_listing()
        || unsafe { foreground_is_the_desktop(front) };
    let stands_over_the_front = unsafe { pin_stands_over(hwnd, front) };
    note_pin_trace!(
        "settle after the setting moved: caret in {} stands-over {} raisable {}",
        pin_trace::window_name(front),
        stands_over_the_front as u8,
        the_front_is_where_the_pin_stands as u8,
    );

    if !the_front_is_where_the_pin_stands || stands_over_the_front {
        return;
    }
    unsafe { take_the_band_and_give_it_back(hwnd, "the setting was turned off") };
    note_pin_trace!(
        "settled: caret in {} stands-over {}",
        pin_trace::window_name(unsafe { GetForegroundWindow() }),
        unsafe { pin_stands_over(hwnd, GetForegroundWindow()) } as u8,
    );
}

/// Whether a pin being put up takes the topmost band for the moment it appears, and gives it back.
///
/// A pin that is a window of its own is put up over everything, whatever the setting says: a window
/// that appears behind the listing it was asked for from is a window the user does not see, and the
/// press that asked for it (SPACE) is one the foreground window got, so `HWND_TOP` would do nothing
/// (see `put_pin_at_the_front`). The band is held for two calls and given back, so nothing of the
/// setting is taken away from it: a window put up this way is one the next click puts behind.
///
/// Asked only of a pin that is *not* already on the screen — a repaint, a drag and a resize are not
/// appearances, and putting the pin in front on every one of them would be a window that could not be
/// put behind anything.
pub(super) fn showing_takes_the_band_to_appear(on_the_screen: bool) -> bool {
    pin_is_its_own_window() && !pin_always_on_top() && !on_the_screen
}

/// Put a window over every other one, and give the band straight back: what a window of this app's own
/// is owed when it has to come forward over a window that holds the foreground.
///
/// **`HWND_TOP` is no way to the front for a process that is not in the foreground.** Windows refuses
/// the place to it — the call answers success and the window stays exactly where it was — so the
/// topmost band is the only road there is, and `HWND_NOTOPMOST` is what puts the window over every
/// ordinary one in one call: the front of exactly the band a pin that is not
/// `Pin Mode → Always On Top` belongs in, reached in a way the foreground window cannot refuse.
/// Nothing of the band is left held, so the next click on another window puts the pin behind it,
/// exactly as any window behaves (see `pin_holds_the_front`).
unsafe fn take_the_band_and_give_it_back(hwnd: HWND, why: &str) {
    // Nobody holds a band this road gives back, whatever it was held for: the window is in the ordinary
    // band from the second call on, and a flag left saying otherwise would have the next placement put it
    // back over every program for a hold that is over (see `PIN_BAND_HELD`).
    PIN_BAND_HELD.store(false, Ordering::SeqCst);

    // **A pin that follows the listing the user is in keeps the band**, which is the one band a
    // listing's activation or its own popup cannot be put over: giving it back here is the pin an
    // ordinary window again, covered by Everything's tooltip over a row's text a tick before its own
    // pick raises it (see `pin_holds_the_band_to_follow` and `raise_pinned_preview`). What this road
    // answers for is a raise into the front of the ordinary band, and the band is already the front of
    // one of its own.
    if PIN_FOLLOWING_BAND.load(Ordering::SeqCst) {
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST) };
        if pin_trace::wanted() {
            note_pin_trace!(
                "band kept: {why} the pin follows the listing the user is in, above={}",
                pin_trace::what_is_above(hwnd)
            );
        }
        return;
    }
    // The pair's band rather than this window's: a film's host that owns the chrome is what takes and
    // gives it back, and Windows puts the chrome in it with the host (see
    // `pin_film_host::place_the_pin_in_the_band`).
    unsafe {
        pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST);
        pin_film_host::place_the_pin_in_the_band(hwnd, HWND_NOTOPMOST);
    }

    // **Which road asked for the flip, and what it left over the window**, read after both writes:
    // a flip is the one road of this app's that can put a pin somewhere the user did not, and where it
    // landed is where the window it went under is named (see `pin_trace::what_is_above`).
    if pin_trace::wanted() {
        note_pin_trace!(
            "band taken and given back: {why} above={}",
            pin_trace::what_is_above(hwnd)
        );
    }
}

/// The pin owes the front: a pick, a take-up or a restore asked for it, and no press that named no
/// file and no window change away from the listing has given it back since.
///
/// It is a flag rather than a question asked of the window because the band is asked for *before*
/// the pick is read (see `arm_pin_to_the_front`), and the window's band at that moment says what the
/// last click left it in rather than what this one is owed.
pub(super) static PIN_FRONT_OWED: AtomicBool = AtomicBool::new(false);

/// Whether the standing pin holds its documents whole in Chromium's viewer — the pin's own
/// mode, which is `Document → Pin Mode → Full Mode` at its take-up and the pin menu's to turn
/// over for that pin alone (see `pin_bubble::switch_document_mode`).
///
/// **A fact of the pin's session rather than a field of it, and rather than the setting**: a
/// pin is one window per process, so its mode is one process-wide answer, and the setting is
/// only where the mode starts — a pin turned back to the single page it draws itself keeps
/// doing so however the setting stands, and one turned whole to the viewer is a reader however
/// the setting stands. **Changing the setting moves no pin that is already up**: it is read at
/// the next take-up and at a pin's end, so every standing pin — a pin of this process or of a
/// detached window — keeps its mode and its viewer until it ends. Read through
/// `the_pinned_document_is_full`, which is the one question every road that would place, paint
/// or load a document for the pin asks.
///
/// Written at every take-up (`begin_a_take_up`), where the mode the pin starts in is decided:
/// the mode a repin asked for where one is owed, the standing pin's own where one stands and
/// none is owed (a swap's second take-up of the same pin), and the effective default where no
/// pin stands (`pinned_document_starts_full`, including the solo pin mode gate). Put back to
/// that default at a pin's end (`forget_the_pins_document_mode`), where no pin stands to have
/// a mode of its own.
pub(super) static PIN_DOCUMENT_FULL: AtomicBool = AtomicBool::new(true);

/// Whether a document pin taken up now starts in `Full Mode`: the `Full Mode` row, except in
/// a solo pin mode where `Full Mode in Solo Pin Mode` has to be on as well (see
/// `AppConfig::pinned_document_starts_full`).
///
/// The fallback for a poisoned configuration lock is `true`: a lock another thread's panic
/// poisoned leaves the mode where the settings start it rather than silently changing it.
fn a_new_pins_document_is_full() -> bool {
    a_pin_gate_answers_true(|config| config.pinned_document_starts_full())
}

/// The mode the next take-up starts in, where a repin has asked for one (see
/// `note_the_next_pins_document_mode`): taken by the take-up that follows it, so an ordinary
/// pin taken up between a repin's ending and its promotion is the one case this must not leak
/// into — the repin sets it in the same tick it promotes, and the promotion's own take-up is
/// the next one made (see the preview loop's repin ask).
pub(super) static PIN_FULL_MODE_NEXT: Mutex<Option<bool>> = Mutex::new(None);

/// Whether the pin that is up holds its documents whole in Chromium's viewer: its own mode
/// (see `PIN_DOCUMENT_FULL`).
///
/// **The fact alone, asked of no lock**: this is read from the menu's paint and the pin's
/// paint, where the pin's own lock is already held by the caller, and from a load thread
/// holding the media's — a question that took the pin's lock here would deadlock against
/// both. The fact is written at every take-up before any of those roads can ask it of the
/// pin being built, and every caller that asks it of a pin not yet standing asks
/// `the_next_take_ups_document_mode` instead (see the take-up's placeholder swap in the
/// preview loop).
///
/// Asked where a document would be loaded as a page rather than a raster, placed, painted or
/// kept across a walk, in place of the setting it was read from while every pin held the
/// setting's mode. The one road that is not a pin's — the viewer thread's walk, which has no
/// pin to ask — is handed the mode with the ask instead (`engines::pdf_viewer::open`).
pub(super) fn the_pinned_document_is_full() -> bool {
    PIN_DOCUMENT_FULL.load(Ordering::Acquire)
}

/// The document mode a take-up in flight starts in: the standing pin's own where one
/// stands (a swap), and the mode the next take-up starts in where none does — the effective
/// default or a repin's ask (see `the_pinned_document_is_full` and
/// `the_next_take_ups_document_mode`).
/// Asked where a pin is being built and its own fact is not written yet: the placeholder
/// swap at its take-up, and the kind a cold pin's stand-in anticipates for it.
pub(super) fn the_take_ups_document_mode() -> bool {
    if pinned() {
        the_pinned_document_is_full()
    } else {
        the_next_take_ups_document_mode()
    }
}

/// The mode the next take-up starts in, without taking it: the mode a repin has asked for
/// where one is owed, and the effective default where none is (see `PIN_FULL_MODE_NEXT` and
/// `pinned_document_starts_full`).
pub(super) fn the_next_take_ups_document_mode() -> bool {
    PIN_FULL_MODE_NEXT
        .lock()
        .ok()
        .and_then(|next| *next)
        .unwrap_or_else(a_new_pins_document_is_full)
}

/// Put the standing pin's document mode where it now stands (see `PIN_DOCUMENT_FULL`):
/// written by a take-up beginning, by a pin ending (`forget_the_pins_document_mode`), and by
/// the tests that stand a pin in a mode. A setting row moved while the pin stands writes
/// nothing here: it is read at the next take-up and never under a standing pin.
pub(crate) fn set_the_pins_document_full(full: bool) {
    PIN_DOCUMENT_FULL.store(full, Ordering::Release);
}

/// Put the pin's document mode back to the effective default, where no pin stands.
///
/// Written at a pin's end (`pin_window::end_pin`), beside the published copies of whether
/// a pin is up. **Order-checked against the repin**: a repin's ask ends the pin first and
/// notes the mode its next take-up starts in only later, at its promotion, into
/// `PIN_FULL_MODE_NEXT`, which `begin_a_take_up` takes — so this reset, which touches neither
/// that note nor a standing pin, cannot overwrite an owed mode. A swap's second take-up is
/// likewise untouched: no end intervenes between a swap's two take-ups, and the standing
/// pin's own mode carries across it (see `begin_a_take_up`).
pub(super) fn forget_the_pins_document_mode() {
    set_the_pins_document_full(a_new_pins_document_is_full());
}

/// Ask for the next take-up to start in `full` rather than in the setting's mode: a repin,
/// whose pin is ended and taken up again through its hover in the other mode (see
/// `note_the_next_pins_document_mode`'s caller in the preview loop).
pub(super) fn note_the_next_pins_document_mode(full: bool) {
    if let Ok(mut next) = PIN_FULL_MODE_NEXT.lock() {
        *next = Some(full);
    }
}

/// Give back a mode noted for the next take-up, where that take-up is not made: a promotion
/// refused (a preset claimed the file, a pin that ended between the ask and the install)
/// must not leave its mode standing for the next pin this process takes up, which starts in
/// the setting's mode like every pin that was not asked for (see `PIN_FULL_MODE_NEXT`).
pub(super) fn clear_the_next_pins_document_mode() {
    if let Ok(mut next) = PIN_FULL_MODE_NEXT.lock() {
        *next = None;
    }
}

/// Begin a take-up: the pin's document mode becomes the mode this take-up starts in — the
/// mode a repin asked for where one is owed, taken here so it answers exactly one take-up;
/// the standing pin's own where none is owed and a pin already stands; and the effective
/// default where no pin stands (see `PIN_FULL_MODE_NEXT`, `the_pinned_document_is_full` and
/// `pinned_document_starts_full`).
///
/// **The standing pin's own, where one stands**: a swap's install queues a second take-up
/// (`PreviewMessage::Pin`) for the file it has just installed onto the pin that is up, and
/// that take-up arrives with nothing noted — the repin's ask, where there was one, was taken
/// by the take-up that began the swap. Reading the setting there again would turn a pin a
/// press switched whole (at the setting off) back to the page under the transparent media
/// its load answered, and a pin switched back to the page (at the setting on) whole under
/// its raster: the same pin's session continuing, not a new pin starting. And a setting row
/// turned while the pin stands writes nothing here either, so the pin keeps its mode until it
/// ends and the setting is read only where no pin stands (see `PIN_DOCUMENT_FULL`).
pub(super) fn begin_a_take_up() {
    let noted = PIN_FULL_MODE_NEXT
        .lock()
        .ok()
        .and_then(|mut next| next.take());
    let full = match noted {
        Some(full) => full,
        None if pinned() => the_pinned_document_is_full(),
        None => a_new_pins_document_is_full(),
    };
    set_the_pins_document_full(full);
}

/// The topmost band is being held for a pick's press: taken with the press, and given back when the
/// grace the press began has run out (see `raise_pinned_preview` and `give_the_band_back`).
///
/// **It is a flag rather than a look at the window for the same reason `PIN_FRONT_OWED` is one**: the
/// band outlives the call that took it by several milliseconds, and every placement of that window in
/// between has to know that the band is not the setting's to give back yet. A pick is installed in that
/// window — the file is read, decoded and shown — and the show places the window, so a placement that
/// answered from the setting alone put the pin back in the ordinary band *before* the click that picked
/// the file had been activated over it: Explorer flashed over the pin on every click, and on none of
/// the arrows, which walk the same files without a press to hold anything (see `band_place`).
pub(super) static PIN_BAND_HELD: AtomicBool = AtomicBool::new(false);

/// How long a request for the foreground is still this app's to make.
///
/// A player's hand-back is a launch's own debt and not a standing permission: the front a launch found
/// in front is asked for long after the launch — a player's window is styled for as long as its film
/// plays — and handing it back then is the app undoing whatever the user has done since. The bound is
/// the wait this app gives a player at all, which is the longest that ask can legitimately be deferred
/// by (see `VIDEO_START_WAIT_SECS` and `pin_film_host::settle_pin_handover`).
pub(super) const A_FRONT_REQUEST_IS_WANTED_FOR: Duration =
    Duration::from_secs(VIDEO_START_WAIT_SECS);

/// Whether a request for the foreground is still the launch's that made it: a request whose wait has
/// run out is a request nothing is coming for.
///
/// The bound is asked the way every wait in this app is — *inside* the bound, not at it: a wait that
/// has reached the time it is given has ended (see `settle_pin_handover` and `VIDEO_START_WAIT_SECS`).
pub(super) fn a_front_request_is_young_enough(asked: Instant, now: Instant) -> bool {
    now.saturating_duration_since(asked) < A_FRONT_REQUEST_IS_WANTED_FOR
}

/// The topmost band is being held for a step between two films: taken where the next film is begun
/// over a picture the pin is still showing, and given back once the source that replaces it has
/// taken the picture (see `hold_the_band_for_the_step` and `give_the_step_band_back`).
///
/// **It is a hold and not the setting.** A pin that is not Always On Top is an ordinary window, and
/// this is the one gap it must stand over the program the user stepped from: the outgoing film's
/// frame is the picture until the incoming player has drawn, and a program raised over the pin while
/// it waits is the swap the user does not see. Every placement asks the setting through `band_place`,
/// so the hold is answered there rather than in each raise.
pub(super) static PIN_STEP_BAND_HELD: AtomicBool = AtomicBool::new(false);

/// When the step hold was taken: a picture that never changes hands is a band this app has to give
/// back by itself, and `VIDEO_START_WAIT_SECS` is how long a player is waited for at all (see
/// `settle_the_step_band_hold`).
static PIN_STEP_BAND_SINCE: Mutex<Option<Instant>> = Mutex::new(None);

/// Whether the topmost band is being held for a step between two films.
#[cfg(test)]
pub(super) fn the_step_band_is_held() -> bool {
    PIN_STEP_BAND_HELD.load(Ordering::SeqCst)
}

/// Take the topmost band for the step that begins the next film over the picture the pin is showing.
///
/// Nothing is taken for a pin that is Always On Top — its band is the setting's and already the
/// topmost one — nor for one that is collapsed, whose window is not the picture. The caller has
/// already established that there is a picture or a cover standing; this is the placement that
/// makes the band real before the player is spawned (see `start_mpv_video_playback`).
pub(super) unsafe fn hold_the_band_for_the_step() {
    if !pinned() || pin_always_on_top() || pin_is_collapsed() {
        return;
    }

    if let Ok(mut since) = PIN_STEP_BAND_SINCE.lock() {
        *since = Some(Instant::now());
    }
    PIN_STEP_BAND_HELD.store(true, Ordering::SeqCst);

    if let Some(pin) = pin_real_window::real_pin_window() {
        unsafe { pin_film_host::place_the_pin_in_the_band(pin, HWND_TOPMOST) };
    }
}

/// Give the band a step took back to the setting: the new source has taken the picture, or nothing
/// is coming to take it.
///
/// **The release is a placement and not a `HWND_NOTOPMOST` of its own**, because a press's own hold
/// is a band this step must not give back: `band_place` is the one answer that knows both holds. A
/// pin that is Always On Top keeps the band it has, and a pin that has gone leaves its window to
/// the teardown that is already on its way.
pub(super) unsafe fn give_the_step_band_back() {
    if !PIN_STEP_BAND_HELD.swap(false, Ordering::SeqCst) {
        return;
    }
    if let Ok(mut since) = PIN_STEP_BAND_SINCE.lock() {
        *since = None;
    }
    if !pinned() || pin_always_on_top() {
        return;
    }
    if let Some(pin) = pin_real_window::real_pin_window() {
        unsafe { pin_film_host::place_the_pin_in_the_band(pin, band_place()) };
    }
}

/// Give the band back where a step's picture never changed hands inside the player-start bound: a
/// player that never draws is one nothing waits for past that bound, and a hold with no release is
/// a pin over every program on a setting that says it must not be (see `PIN_STEP_BAND_HELD`).
pub(super) unsafe fn settle_the_step_band_hold() {
    if !PIN_STEP_BAND_HELD.load(Ordering::SeqCst) {
        return;
    }
    let Some(since) = PIN_STEP_BAND_SINCE.lock().ok().and_then(|since| *since) else {
        return;
    };
    if since.elapsed() < Duration::from_secs(VIDEO_START_WAIT_SECS) {
        return;
    }
    note_pin_trace!(
        "step band released: no picture changed hands in {}ms",
        since.elapsed().as_millis()
    );
    unsafe { give_the_step_band_back() };
}

/// Say that a pin that is up owes the front: what a take-up, a pick and a restore each ask for.
///
/// A pin that is Always On Top owes nothing of its own — its band is the setting's — and neither
/// does one whose `Move To Top` row is off, because that row is the whole of what says an update
/// puts the pin in front of what it was behind. A collapsed pin has no window in any band until it
/// is restored, and the restore is one of the doors that asks again — except where the update is
/// itself what restores it, which is the same row's other answer (see
/// `bring_a_put_away_pin_back`).
pub(super) fn arm_pin_to_the_front() {
    if !a_pin_may_hold_the_front(
        pinned(),
        pin_always_on_top(),
        pin_is_collapsed(),
        pin_update_move_to_top(),
    ) {
        return;
    }

    PIN_FRONT_OWED.store(true, Ordering::SeqCst);
}

/// Whether the window itself is in the topmost band right now, which is what a demotion has to take
/// away and what a raise into the band is asked to keep.
///
/// It is read off the window rather than from `PIN_FRONT_OWED` because the band can be entered by a
/// road that is not the flag's — a resize re-asserts the place a carried window has — and a demotion
/// that trusted the flag alone would leave that window over the listing it just went behind.
pub(super) unsafe fn window_holds_the_topmost_band(hwnd: HWND) -> bool {
    !hwnd.is_invalid() && GetWindowLongPtrW(hwnd, GWL_EXSTYLE) & WS_EX_TOPMOST.0 as isize != 0
}

/// Whether a pin that is up is shown the file the user picks next, as the configuration has it
/// (see `Pin Mode → Update Preview`). It is read on both sides of the swap: by the Explorer hook
/// before it watches for anything at all, and here before one is taken up.
pub(super) fn pin_update_enabled() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_update_enabled)
        .unwrap_or(DEFAULT_PIN_UPDATE_ENABLED)
}

/// Whether an update also brings the pin in front of what it was behind, as the configuration has
/// it (see `Pin Mode → Update Preview → Move To Top` and `raise_pinned_preview`).
pub(super) fn pin_update_move_to_top() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(DEFAULT_PIN_UPDATE_MOVE_TO_TOP)
}

/// Whether the standing pin is shown the file the listing picks, as the press road is told it
/// (see `app::seam::PIN_FOLLOWS_THE_LISTING`): a pin whose window is up, whose `Pin Mode → Update
/// Preview` is on, and that is not a window of its own.
///
/// **`Move To Top` is not asked here, and asking it was the fault.** That row is about the raise an
/// update owes the pin, not about whether the pin follows the listing's picks: a pin with the row
/// off is still shown the file the listing picks where it stands, so a press in that listing is a
/// pick and not the press that puts the pin behind it (see `the_pick_road_answers`).
pub(super) fn a_pin_follows_the_listings_picks(
    pin_up: bool,
    updates: bool,
    detached: bool,
) -> bool {
    pin_up && updates && !detached
}

/// Whether a pin collapsed into its bubble holds the video it is playing where it is, as the
/// configuration has it (see `Pin Mode → Pause on Minimize`). It is read by the tick that
/// keeps a collapsed pin's playback in step with the bubble, so a switch thrown while the pin
/// is a bubble is answered on the next tick (see `settle_bubble_playback`).
pub(super) fn pin_pause_video() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_pause_video)
        .unwrap_or(DEFAULT_PIN_PAUSE_VIDEO)
}

/// And the same question about a sound, asked in the same place (see
/// `Pin Mode → Pause on Minimize`).
pub(super) fn pin_pause_audio() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_pause_audio)
        .unwrap_or(DEFAULT_PIN_PAUSE_AUDIO)
}

/// Whether a double-click on a pinned window puts it in the middle of the screen it stands on, as
/// the configuration has it. It is read as the second press of a pair arrives, which is the only
/// moment the question is asked: a switch thrown while a pin is up is answered by the next
/// double-click rather than by the next pin.
pub(super) fn pin_double_click_center() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_double_click_center)
        .unwrap_or(DEFAULT_PIN_DOUBLE_CLICK_CENTER)
}

/// Whether a double-click on a pinned window puts it back to the size the scaling settings ask for
/// the kind it is showing, as the configuration has it — the other half of what the pair asks for,
/// read beside the first and at the same moment (see `pin_double_click_center`).
pub(super) fn pin_double_click_reset_size() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_double_click_reset_size)
        .unwrap_or(DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE)
}

/// Where a pin the minimize button puts away goes — the round bubble on the desktop, or the app's
/// own button in the taskbar, as the configuration has it (see `Pin Mode → Minimize`).
///
/// It is read the moment the minimize button is pressed rather than every tick: which of the two
/// a pin is away as is settled when it is put away, and a switch thrown while one is already away
/// is the next minimize's (see `collapse_pin`).
pub(super) fn pin_minimize_to() -> PinMinimizeTo {
    CONFIG
        .lock()
        .map(|config| config.pin_minimize_to)
        .unwrap_or(DEFAULT_PIN_MINIMIZE_TO)
}

/// Say on the run's trace that a press of the pin key came to this loop and pinned nothing, and why.
///
/// **The two faults a pin key that does nothing can be are told apart here**: a press the loop never took
/// is said by the absence of any line at all — the hook or the chord that counts it is the fault — while a
/// press it took and refused is a line with the reason (`RHP_SEAM_TRACE`, and `shell::key_input`'s own
/// start-up line for whether this process binds the key's mouse half at all).
fn note_the_pin_key_decided_nothing(reason: &str) {
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: pin key: nothing pinned — {reason}");
    }
}

/// How long an owed promotion waits for its hover to settle before the cold fallback is
/// taken where nothing still says a wait is running (see the preview loop's owed asks).
///
/// Three spinner delays, as it has always been: a hover that is merely slow is promoted
/// off its own frame, never hurried onto the cold road by this.
pub(super) const OWED_PROMOTION_GRACE: Duration = Duration::from_millis(750);

/// The hard bound on an owed promotion: past it the cold fallback is taken whatever still
/// says a wait is running, so no wedged pending, measure or page state can keep an owed
/// promotion — and with it every later pin-key press, which the owed ask gates — standing
/// for the rest of the run.
///
/// Generous against the grace, and against the longest wait a hover is legitimately given
/// (`OFFICE_RENDER_WAIT_SECS`, 25 s): a conversion merely being slow settles long before
/// this and is promoted off its frame as ever. What reaches it is a wait nothing answers,
/// where the cold road — which loads the file itself at the pin's size, behind its own
/// waiting — is the press's remaining answer, and in a mode with no cold road the owed ask
/// is simply let go, freeing the next press.
pub(super) const OWED_PROMOTION_HARD_DEADLINE: Duration = Duration::from_secs(60);

/// Whether an owed promotion falls back to the cold road now: past the grace with nothing
/// still waiting (`grace_clear` — no load in hand, no measure running, no page on the way,
/// and the file on screen is not the owed one), or past the hard deadline whatever still
/// says waiting.
///
/// The deadline half is what `grace_clear` alone could never promise: every predicate in
/// it is a state another road owns, and one of those roads wedged — a load nothing lands,
/// a measure nothing ends, a page forever on the way, the owed file itself standing
/// unsettled on screen — left the owed ask standing, and the gate on it ate each later
/// press whole. Asked by the preview loop where it settles its owed asks, so the
/// settled-on-another-file case reaches the deadline too rather than being shielded by
/// the settled check that precedes it there.
pub(super) fn owed_promotion_fallback_due(elapsed: Duration, grace_clear: bool) -> bool {
    elapsed > OWED_PROMOTION_HARD_DEADLINE || (elapsed > OWED_PROMOTION_GRACE && grace_clear)
}

/// Let go of both owed promotions at once, answering whether either stood: a fresh pin-key
/// press superseding the ask that gates it.
///
/// The press has already been drained by the time this is asked, beside the cold gates it
/// would otherwise be dropped at: keeping the owed ask would spend that press on nothing
/// and leave the gate standing for the next one, which is how one wedged ask swallowed
/// every press after it. Letting go here lets the press be answered afresh — settled if
/// its hover has settled in the meantime, the cold road if a hover is up unsettled, a
/// newly raised hover and a newly owed promotion if nothing is on screen — and the hard
/// deadline bounds the new ask the same way. Generic over the two asks' shapes (the cold
/// press's file and instant, the repin's file, instant and mode) because they are the
/// loop's own locals, which this file does not name.
pub(super) fn supersede_owed_promotions<C, R>(
    cold_promote_owed: &mut Option<C>,
    repin_owed: &mut Option<R>,
) -> bool {
    let cold_taken = cold_promote_owed.take().is_some();
    let repin_taken = repin_owed.take().is_some();
    cold_taken || repin_taken
}

/// The pin a key press asks for, if there is anything on screen to pin: the file the preview
/// is of, and the box it occupies at this moment.
///
/// Nothing is pinned while a load is still running. What is on screen then is a spinner, and a
/// spinner is a promise rather than a preview — pinning one would leave a window standing over
/// a file that had not been read yet, and nothing in the pin's own machinery would ever take
/// it down.
pub(super) fn pin_what_is_on_screen(
    current_show: &Option<PreviewMessage>,
    pending: Option<&PendingLoad>,
    awaiting_first_frame: bool,
) -> Option<PreviewMessage> {
    if pending.is_some() {
        note_the_pin_key_decided_nothing("a load is in hand");
        return None;
    }

    // A video the media engine plays is loaded before its first frame is decoded, and what
    // the window holds until then is the spinner (or the hover before it) at the wait's own
    // box. Pinning that is pinning a promise — and for a hover replay that kept the spinner
    // visible it is a pin taken up at the spinner's corner, over the pointer, rather than at
    // the box the video was laid out in (see `FirstFrameWait`).
    if awaiting_first_frame {
        note_the_pin_key_decided_nothing("a first frame is still coming");
        return None;
    }

    let Some(path) = current_show.as_ref().and_then(show_path).cloned() else {
        note_the_pin_key_decided_nothing("no preview on screen");
        return None;
    };

    // A document, a specimen and a page of HTML are settled by the engine rather than by
    // the media, and the wait above is what stands in for the engine while it is not (see
    // `pin_screen_is_settled`).
    let engine_draws = engine_kind_of(&path).is_some()
        && webview_preview::showing_path().as_deref() == Some(path.as_path());
    if !pin_screen_is_settled(current_media_type(), engine_draws) {
        note_the_pin_key_decided_nothing("the screen is not settled");
        return None;
    }

    let rect = preview_screen_rect()?;
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: pin key: pinning {}", pin_trace::path_name(&path));
    }
    note_pin_trace!(
        "pin key: {} hover rect {}",
        pin_trace::path_name(&path),
        pin_trace::a_box(rect)
    );
    Some(PreviewMessage::Pin {
        path,
        rect,
        // The pin key's own request is the pin arriving: no pin is up yet, because this file is
        // the one it comes up on (see `the_pin_takes_the_file_up`).
        arriving: true,
    })
}

/// Whether a file an install was asked for is one this window still takes up.
///
/// **A file the pin key asked for is the pin arriving**, and it arrives with no pin standing
/// because that is what arriving is: the hover's file is the first file the window is shown, and
/// the take-up is what puts the pin up at all. Reading "no pin standing" as "a pin that has
/// ended" refused it — the pin key then did nothing at all, however long the hand waited.
///
/// Every other install is a file stepping onto a pin that is up, and that pin can end between the
/// pick and the install: the watchdog ends a hung one from its own thread (see `tick` and
/// `Reason::Hung`). A file whose window has gone is not one to write the pin's state for — the
/// take-up writes that state whole, so it would re-create the pin it belongs to.
pub(super) fn the_pin_takes_the_file_up(arriving: bool) -> bool {
    arriving || pinned()
}

/// Whether what is on screen is a preview rather than a promise: either a frame this app has
/// finished making, or a page the engine has finished drawing.
///
/// The media answers it for everything this app draws, and cannot answer it for the three
/// kinds the engine draws: nothing of this app's goes on screen behind a document, a specimen
/// or a page of HTML, so what is left in the media slot is either nothing at all or the spinner
/// that stood in for the page until it landed — and the page's landing takes the wait without
/// touching the slot (see the loop's `webview_preview::showing_path`). Asking the media is
/// therefore what left the pin key doing nothing at all over every file the browser draws.
///
/// The engine says it by naming the file its window is showing, which is published only once a
/// document has actually been put up: a browser still coming up, a page that has not landed and
/// a navigation that failed all leave the name of something else, or of nothing (see
/// `webview_preview::showing_path`).
pub(super) fn pin_screen_is_settled(media: Option<MediaType>, engine_draws: bool) -> bool {
    if engine_draws {
        return true;
    }

    media.is_some_and(|kind| !kind.is_loading())
}

/// Take the pin down from the loop's own tick, answering with the message that does it.
///
/// The state goes first, and that is the whole of what this function is: what follows is the
/// ordinary take-down a hover's dismissal goes through — the window comes down, the player is
/// ended, the media goes — and it must not be refused by the pin's own guards. The bubble a
/// collapsed pin left goes with it, and so does the record of a pin having been up at all,
/// which is what lets the next hover through (see `pin_window::end_pin`).
///
/// `reason` is said rather than chosen as a road, because the road used to be a free choice and
/// the watchdog's copy of this list is what that cost: a pin it cleared kept the keyboard it had
/// claimed, kept a focusable window, and left a queued walk to be answered into a pin that no
/// longer existed. Every reason but `Reason::Hung` is this road, and the bubble is taken down
/// here because the loop's own take-down does not know about it.
pub(super) fn end_pin_state(reason: Reason) -> PreviewMessage {
    // A pin's PDF viewer is a browser of its own and outlives no pin: one left running behind a
    // window that has gone is a document nobody can reach (see `engines::pdf_viewer`).
    crate::engines::pdf_viewer::close_all();

    let owed = end_pin(reason, &Win32PinWindow);

    // **Cleared after the teardown, not before it.** The teardown asks which window the pin stands in
    // — it lets go of the capture, gives the keyboard back and takes the window down — and a pin
    // whose flag was cleared first answered with the preview's window: a hidden window of the hover's
    // was released and hidden a second time while the pin's own was left standing on the screen with
    // a capture nothing would let go of (see `pin_stands_in_its_own_window`, `pinned_window`).
    pin_stands_in_its_own_window(false);

    debug_assert_eq!(
        owed,
        PinHide::WithTheTakeDown,
        "the loop's own tick brings the window down as part of the message below"
    );

    PreviewMessage::Hide
}

/// The window a road out of a pin acts on: this app's own, and the only one there is.
///
/// The first of the two adapters. Every operation is a handle read from the slot its own
/// window was created into, or a call on the thread that window belongs to, which is why the
/// whole trait is `isize` rather than `HWND` (see `pin_window::PinWindow`).
#[derive(Clone, Copy)]
pub(super) struct Win32PinWindow;

impl PinWindow for Win32PinWindow {
    fn hwnd(&self) -> isize {
        pinned_window().0 as isize
    }

    fn foreground(&self) -> isize {
        // Safety: asks the desktop which window is in front. Nothing is dereferenced and no handle
        // of a caller's is named.
        unsafe { GetForegroundWindow().0 as isize }
    }

    fn pointer(&self) -> Option<(i32, i32)> {
        cursor_screen_point()
    }

    fn window_box(&self, hwnd: isize) -> Option<ScreenRegion> {
        let (left, top, width, height) = window_origin(HWND(hwnd as *mut _))?;
        Some((left, top, left + width, top + height))
    }

    fn capture(&self, hwnd: isize) {
        // Safety: the handle is this app's own preview window, and a capture is held per thread —
        // only the thread the press was delivered on can take one, and every caller of this is a
        // message on this thread's own window procedure. The call is refused rather than acted on
        // for a window that has since gone.
        let _ = unsafe { SetCapture(HWND(hwnd as *mut _)) };
    }

    fn release_capture(&self, hwnd: isize) {
        // Safety: the handle is read from the slot this app's own preview window was created
        // into and is only asked to give up a capture it may hold, which it checks before
        // releasing. A window that has since gone is refused by the call rather than acted on.
        unsafe { release_pin_capture(HWND(hwnd as *mut _)) }
    }

    fn set_focusable(&self, hwnd: isize, focusable: bool) {
        // Asked before the call: a style a run has to know the window wore while it was still
        // focusable is one the window no longer answers with afterwards.
        if pin_trace::wanted() {
            note_pin_trace!(
                "set_focusable {} {}",
                pin_trace::a_window_description(HWND(hwnd as *mut _)),
                focusable as u8
            );
        }
        // Safety: the handle is this app's own preview window, and only its extended style is
        // touched. A window that has since gone is refused by the calls rather than acted on.
        unsafe { pin_set_focusable(HWND(hwnd as *mut _), focusable) }
    }

    fn set_focus(&self, hwnd: isize) {
        let asked =
            pin_trace::wanted().then(|| pin_trace::a_window_description(HWND(hwnd as *mut _)));
        // Safety: asks the keyboard for a window, and names this thread's own. Neither is a
        // dereference and neither can fail.
        let _ = unsafe { SetFocus(HWND(hwnd as *mut _)) };
        if let Some(asked) = asked {
            // What the call answered rather than what it was asked for: the claim is written on the
            // same answer (see `pin_window::take_keyboard`).
            note_pin_trace!(
                "set_focus {asked} -> focus={}",
                pin_trace::a_window_description(unsafe { GetFocus() })
            );
        }
    }

    fn set_foreground(&self, hwnd: isize) {
        let asked =
            pin_trace::wanted().then(|| pin_trace::a_window_description(HWND(hwnd as *mut _)));
        // Safety: names a window to bring to the front. The handle is either this app's own
        // preview window or the one that was in front a moment ago, which by then is a live
        // window or a handle to one that has since gone — in which case the call is refused
        // and nothing else is disturbed.
        let _ = unsafe { SetForegroundWindow(HWND(hwnd as *mut _)) };
        if let Some(asked) = asked {
            // **A grant raises the window it names**, so the pin's own place in the z-order is read
            // after the ask: a hand-back to a window behind the pin leaves the pin under it.
            let pin = self.hwnd();
            note_pin_trace!(
                "set_foreground {asked} asked -> foreground={} pin above={}",
                pin_trace::a_window_description(unsafe { GetForegroundWindow() }),
                pin_trace::what_is_above(HWND(pin as *mut _))
            );
        }
    }

    fn hide_pin_windows(&self) {
        // Safety: each handle is read from the slot its own window was created into, and each
        // is only asked to hide. The stand-ins a collapse can leave — the bubble and the taskbar
        // one — go with them (`hide_minimized_pin`), and a handle to a window that has since gone
        // is refused by the call rather than acted on.
        unsafe {
            hide_pinned_windows();
            hide_pin_taskbar();
        }
        hide_minimized_pin();

        // **A pin that is gone holds no button's still, and the window it stood in is kept between
        // pins.** The picture is the last pin's, and a forced still left on a window the next pin
        // stands in is a hover drawn once and frozen after that (see
        // `pin_taskbar_mirror::forget_the_pin_picture`, `pin_taskbar::the_buttons_still_is_the_apps_own`).
        if let Some(pin) = pin_real_window::real_pin_window() {
            unsafe { pin_taskbar::the_buttons_still_is_the_apps_own(pin, false) };
        }
        pin_taskbar_mirror::forget_the_pin_picture();
    }

    fn hide_pin_bubble(&self) {
        // The bubble and the taskbar stand-in are this app's own windows and hiding them is a
        // plain call on a handle read from the slot each was created into, with nothing this fn
        // has to be unsafe about. Both are taken down because a pin that ends must leave neither
        // behind, whichever of the two it was put away as.
        //
        // **Both, and not through `hide_minimized_pin` alone.** That call leaves the taskbar
        // stand-in up for a pin that is not Always On Top, because the pin on the screen wears one
        // too and a restore must not take it away — but this road is a pin that *ends*, and a
        // button left behind it is a taskbar entry for a window with nothing in it, which is what
        // a hover over it then finds (see `pin_taskbar`). The stand-in is destroyed rather than
        // kept hidden: the next pin that needs one makes it again (see `close_pin_taskbar`).
        hide_minimized_pin();
        unsafe { close_pin_taskbar() };
    }

    fn show_pin_bubble(&self, anchor: ScreenRegion) {
        unsafe { show_pin_bubble(anchor) };
    }

    fn destroy_pin_bubble(&self) {
        let _ = destroy_pin_bubble();
    }

    fn install_pin_surface(&self, _box_: ScreenRegion) {
        let hwnd = HWND(self.hwnd() as *mut _);
        if !hwnd.is_invalid() {
            unsafe { show_pinned_window(hwnd) };
        }
    }

    fn repaint(&self) {
        // Safety: the handle is read from the slot this app's own preview window was created
        // into, and the paint is a layered-window blit of a surface this app drew for exactly
        // this window. A window that has since gone is refused by the call rather than acted on.
        let hwnd = HWND(self.hwnd() as *mut _);
        if !hwnd.is_invalid() {
            unsafe { render_layered_preview(hwnd) };
        }
    }

    fn post(&self, hwnd: isize, message: u32) {
        // Safety: the handle is read from the slot the window was created into, and the message
        // asks only for something this window does to itself. A window that has since gone is
        // refused by the call rather than acted on.
        let _ = unsafe { PostMessageW(HWND(hwnd as *mut _), message, WPARAM(0), LPARAM(0)) };
    }
}

/// The rest of what a pin's end has to settle, which is not the pin.
///
/// The pin's own window, its keyboard claim and the commands its chrome had queued are fields
/// of its state, and `pin_window::end_pin` settles those with the window work in one list. The
/// three things here are each somebody else's: the walk the planner is working on, the bubble's
/// drag latch and the box a drag had left the window at. They stay where they are because their
/// owners are elsewhere — the planner holds its lock across a `Condvar::wait_timeout`, and the
/// bubble and the box are windows of their own — but they are settled from the same one exit, so
/// a fourth road out of a pin cannot leave them standing.
///
/// And the window the card's menu was drawn in, which goes with the pin for the same reason the
/// bubble's does: it is a window this app put up standing for a pin that has gone, and a panel
/// nothing will ever paint again is a window the desktop keeps for nothing (see
/// `pin_menu_window`).
///
/// It is a separate function and not part of the state for the same reason it is separate from
/// the teardown's own list: it holds three locks in turn, none of them the pin's, and a reader
/// that wanted one lock for a pin's end would be holding the planner's.
pub(super) fn end_pin_beside_the_state() {
    // A walk is the same answer to the same question a queued command is — a caption button
    // asking for the next file, worked out for a pin that has gone.
    if let Ok(mut jobs) = PIN_JOBS.0.lock() {
        *jobs = None;
    }

    // A drag on the bubble is a drag on a window that is going away, and the latch that says
    // one is in progress is what tells a click on it from a drag; left standing, the next
    // bubble treats a press as the end of a drag that began before it existed. And the latch
    // that says the bubble has been carried somewhere, which the next bubble starts without
    // (see `restore_pin`).
    PIN_BUBBLE_MOVED.store(false, Ordering::Release);
    PIN_BUBBLE_CARRIED.store(false, Ordering::Release);
    if let Ok(mut drag) = PIN_BUBBLE_DRAG.lock() {
        *drag = None;
    }

    // A box a drag has left a pinned window at is a layout for a window that is going away, and
    // a take-down that kept it laid the next pin out into a box the user dragged a window they
    // can no longer see into.
    if let Ok(mut request) = PIN_BOX_REQUEST.lock() {
        *request = None;
    }

    // **A picture a hand was holding on its frame is let go of with the pin.** A pin taken down
    // mid-drag never reaches the release that would let go, and the hold is a static rather than a
    // field of the pin: left standing, every picture the next pin of that file plays would stand on
    // the frame the last hand left it on (see `hold_the_picture_on_its_frame`).
    hold_the_picture_on_its_frame(false);

    // And the frames a picture that plays was read into: a run held for a pin that has gone is a
    // run nothing will be shown from, and one of a long animation is the largest single thing this
    // app holds. It goes with the pin rather than with the process (see `pin_index` and
    // `pin_scrub`).
    pin_scrub::forget();
    pin_index::forget();

    // And the folder scans the walk has read: they belong to the pin's folder session rather than
    // to the process, so a pin that has gone does not keep a listing of a folder it was stepping
    // through (see `pin_navigation`).
    pin_navigation::clear_folders();

    // And the rows a sound's playlist band held: they are the pin's own list, and a pin that has
    // gone has no band to show them in (see `pin_playlist`).
    pin_playlist::clear_playlist();

    // **The decode a collapsed bubble was reading beside its player goes with the pin.** It is
    // settled inside the bubble repaint while a bubble stands, and a pin closed straight from the
    // bubble never reaches that tick: left running, the decode outlives the pin it was begun for.
    // Settling with no bubble standing is the answer for one that is already gone, and cheap.
    bubble_stream::settle(false, None);

    // Flush any deferred hover-preview hide immediately so unpin never leaves PREVIEW_HWND up.
    flush_deferred_preview_hide();

    // And the window a pinned mpv film was drawn in — the host, a child of the pin's on the child
    // road and a window of the desktop's that owns the pin's chrome on the default one — with the
    // player it held: it is a window of this app's own, and one left standing for a pin that has gone
    // is a black band in the next pin's picture (see `pin_film_host`). The player is the loop's own
    // kill road's, which is asked for by the take-down the message below is.
    unsafe {
        pin_film_host::take_down_the_pin_film_host();
    }

    // And the window the card's menu was drawn in, if one is up: it is a window of this
    // app's own standing for a pin that has gone, exactly as the bubble is, and a panel
    // nothing will ever paint again is a window the desktop keeps for nothing. The window is
    // destroyed rather than kept hidden; the next menu makes one again (see `pin_menu_window`).
    unsafe {
        destroy_pin_menu_window();
    }

    // And the relaunch that never landed: a pin taken down with one in flight behind its cover —
    // a walk stepping off, the watchdog — leaves a player nothing will ever show. It dies
    // unpublished rather than lingering, and reaped rather than orphaned. Only a confirmed kill
    // forgets the record; a kill not yet taken stays pending — and the pin is going away, so no
    // settle will ever retry it. That half is handed to the orphan reaper that outlives the pin,
    // which asks again on every tick until the death confirms: never dropped, never waited on
    // (see `retire_orphaned_player`).
    if pending_pinned_relaunch().is_some() {
        let _ = reap_superseded_relaunch();
        if let Some(still) = pending_pinned_relaunch() {
            retire_orphaned_player(still.pid);
            clear_pending_pinned_relaunch();
        }
    }

    // And the player a step of the walk parked behind the picture it was leaving: it is kept on
    // screen until the player the step began has taken the picture over, and a pin that ends has no
    // picture left to hand it over — so it is ended here rather than left to the loop's own settle,
    // which is the answer for a pin that keeps standing but not for one that does not (see
    // `settle_the_retirement_for_a_pin_that_is_going`). Without this a pin that had been stepped
    // and was closed left a whole player of its own running, and the window it draws in standing,
    // over the listing the next hover was made in.
    settle_the_retirement_for_a_pin_that_is_going();

    // And the same for the wait a take-up on a hover's film began: a pin closed while its own player
    // was still opening the file has no picture to hand over and no window for one to be shown in,
    // so the wait is disarmed and the hover it froze is ended with it (see
    // `settle_the_handover_for_a_pin_that_is_going`).
    unsafe {
        pin_film_host::settle_the_handover_for_a_pin_that_is_going();
    }
}

/// Whether the thing a pin is a window onto is still there.
///
/// Two kinds of media can go away on their own, because something outside this thread is
/// drawing them: a video FFmpeg's player is playing, and a document or a specimen the browser
/// is drawing. Each is a process this app started and does not own, and a pin whose process
/// has died is a window onto nothing — so it comes down and previews resume, which is the half
/// of "until it is closed, or it comes apart" that is not a button.
///
/// A sound is deliberately not one of them, whichever player is behind it. A card is text this
/// app draws, and its player plays the pass it was given and stops, so a player that is not
/// running is the moment between two passes rather than a pin onto nothing — asking about it took
/// the window down at the end of every pass (see `wrap_audio_player`). A card whose player never
/// came back at all is a card with a still clock, which is what a machine with no output device
/// gives, and the window stays up over it.
///
/// And the question is whether the thing is *there*, not whether it has drawn anything yet: a
/// browser still coming up, and a document it has been asked for that has not landed, are a pin
/// with something to be a window onto (see `webview_preview::is_behind`).
///
/// What `navigating` is for is the case where the player is not running *because* this app is
/// asking for a different file, which is not a pin that came apart at all. A swap empties the
/// slot this is read out of before it knows whether the file it is swapping in will play (see
/// `swap_pinned_media`), so a refused swap leaves a pin with nothing behind it — and read as a
/// pin that came apart, that took the window down a tick before the walk could step onto the next
/// file. That is why a corrupted film closed a pinned window while a corrupted picture did not: a
/// picture is refused by the plan, which empties nothing (see `pin_step_off`).
pub(super) fn pin_media_is_alive(navigating: bool) -> bool {
    // A pin that is already being shown another file is a pin with something to be a window onto:
    // whether the player behind the file it is showing right now has gone is answered by what is
    // being shown instead, and not by this.
    if navigating {
        return true;
    }

    // What kind it is, is taken in one look and the lock is let go of before anything is asked
    // *about* the answer. What a player's liveness is asked through — `is_video_process_running`
    // — reads the media itself, so asking it with the media already locked by this thread is
    // asking for a lock this thread owns, which is not a wait but a stop: the preview loop would
    // never draw another frame, and the pinned window would stand there answering nothing for the
    // rest of the run.
    let kind = {
        let Ok(media) = CURRENT_MEDIA.lock() else {
            return true;
        };
        let Some(media) = media.as_ref() else {
            // Nothing is on screen: a pin with no media behind it has already come apart.
            return false;
        };

        media.media_type
    };

    // What the bubble parked is not something that came apart: a player this app ended, or an
    // engine it paused, is the pin's media still — what the pin is a window onto has not gone
    // anywhere, and the restore that follows is what puts it back (see `BubblePause`). Asked
    // before the kinds below, one of which would answer "gone" about a player that is
    // deliberately not running.
    if pin_bubble_pause().is_some() {
        return true;
    }

    // **And neither is a pin whose place on the screen is the round bubble.** What a bubble shows
    // is a picture this app holds — a frame read beside the film, a frame the media engine drew, or
    // the still the collapse grabbed — so a film whose player has gone leaves the circle standing on
    // that picture rather than taking the whole pin down: a bubble is not a window onto nothing, and
    // one that vanished over a player nobody is watching would take with it the only way back to the
    // file it was showing. What a *walk* leaves behind is the whole of what this is for: a step's
    // file whose player never came up — one the engine refused, one a swap for another film ended on
    // its way — is read here as the pin having come apart, which closed a bubble over a press that
    // was only asking for the next file (see `PinStep`, `abandon_pin_swap`).
    //
    // The pin is what comes apart instead where it is *restored*: a window put back up on a film
    // whose player is still gone is read without this exemption, which is the same answer the film
    // was owed all along. A pin collapsed into the taskbar stand-in is answered the same way, and
    // the cost of it is a stand-in that outlives its film rather than a pin that comes apart — an
    // icon the user has to click or close, against a bubble lost for a press nobody asked to end it.
    if pin_is_collapsed() {
        return true;
    }

    match kind {
        MediaType::Video => {
            // A relaunch in flight is a pin that is up: the player the loop began for it has not
            // taken the picture over, and the one before it is still drawing (see
            // `relaunch_pinned_player`). A player that is gone with its replacement on its way is
            // not a pin that came apart either.
            if a_relaunch_is_in_flight() {
                return true;
            }
            is_video_process_running()
        }
        // A card is this app's own text and a player this app started, and the player is
        // between passes rather than gone — the whole of what is asked about here is above.
        MediaType::Audio => true,
        MediaType::NativeVideo => video_player::is_playing(),
        // A document or a specimen is the browser's, and what says it is still there is the
        // engine standing behind the file rather than a window with pixels in it: a window is
        // what a browser being *started* has none of yet, and reading that as "gone" closed a
        // pin the moment it was shown the first document of a run — the browser has to come up
        // before it can be checked for, so the check has to know what coming up looks like (see
        // `webview_preview::is_behind`). Which file that is, is the pin's to say rather than the
        // media's, and it is read here because the media's own lock has been let go of by now:
        // the two are taken one after the other, never across each other.
        MediaType::EngineSvg | MediaType::EngineFont => {
            pinned_media_owner().is_some_and(|(path, _)| webview_preview::is_behind(&path))
        }
        // A frame this app holds is a frame nothing outside this thread can take away, and the
        // mark a failed file stands as is exactly that: a window with the cross in it is a window
        // with a file's own shape in it, and reading it as a window onto nothing is what closed
        // the pin of a file put straight onto a corrupted one. The arm is written out rather than
        // left to the catch-all below because it is load-bearing — the catch-all happens to answer
        // the same way today, and nothing would say so if it stopped (see `show_pin_failure`).
        MediaType::Unplayable => true,
        // A frame this app holds is a frame nothing outside this thread can take away.
        _ => true,
    }
}

/// How long a player behind a file a pin has just been started is given to draw something of it
/// before a player that is not there is read as one that died rather than as a pin that came
/// apart.
///
/// It is a give-up rather than a wait anything is expected to reach, and it is well under
/// `VIDEO_START_WAIT_SECS` on purpose: that is how long a start may run while a *window* is on its
/// way up, where a player that is gone has plainly died and only the window has not appeared yet.
/// What is asked about here is the other way round — a player that is not there — and FFmpeg's
/// player opens a file it cannot read, prints its complaint and exits well inside a second, so a
/// third of that is a hundred times over the answer's own arrival. Past the give-up a player that
/// is gone is a film watched to its end or a window the user closed, and neither is a file to step
/// over.
pub(super) const PIN_PLAYER_GIVE_UP: Duration = Duration::from_secs(3);

/// The file a pin is showing whose player died without ever drawing anything of it, if what is on
/// screen now is such a file.
///
/// It is the question `pin_media_is_alive` asks from the other side: that one is whether what the
/// pin is a window onto is still there, and this is whether what was there ever arrived. The two
/// players fail in different ways and each is asked in its own terms. The engine takes a file it
/// cannot draw and then hands over no frame of it — or reports an error and hands over nothing at
/// all — which `failing_before_a_frame` is the whole of, and which already excludes a file that
/// played and died afterwards. FFmpeg's player leaves no such record: it is either running or it
/// is not, and all that says a file was refused rather than watched is that it is not running and
/// has not been running long.
///
/// Which file it is is the pin's to say rather than the media's, for the reason written down where
/// the kind is taken: the media's own lock is let go of before anything is asked about the player,
/// because what a player's liveness is asked through reads the media. `player_started` is when
/// the player behind what is on screen now was started, read here rather than asked of the player
/// because a player that does not exist cannot say when it began.
pub(super) fn pin_media_failed_before_a_frame(player_started: Option<Instant>) -> Option<PathBuf> {
    // The kind is taken in one look and the lock is let go of with the statement, before anything
    // is asked *about* the answer — the reason `pin_media_is_alive` writes down at length.
    let kind = CURRENT_MEDIA
        .lock()
        .ok()?
        .as_ref()
        .map(|media| media.media_type)?;

    match kind {
        // The file the engine is failing at, and it is this file: a pin is a window onto the file
        // it is showing and not onto whatever session happens to be running.
        MediaType::NativeVideo => video_player::failing_before_a_frame()
            .or_else(video_player::a_video_only_retry_failed)
            .filter(|path| pinned_path().as_deref() == Some(path.as_path())),
        MediaType::Video => {
            // A player ended for a relaunch is not a file that failed: its replacement is on its
            // way, which is exactly how `pin_media_is_alive` reads the same fact. Without this a
            // tick inside the give-up window reads the relaunch as a dead file and the pin falls
            // to the failure mark before the replacement can arrive.
            if a_relaunch_is_in_flight() {
                return None;
            }

            if is_video_process_running() {
                return None;
            }

            player_started
                .filter(|started| started.elapsed() < PIN_PLAYER_GIVE_UP)
                .and_then(|_| pinned_path())
        }
        // Everything else a pin can be showing is either this app's own drawing or something with
        // a wait of its own on being up, and a player that refused the file is not what those
        // come apart over.
        _ => None,
    }
}

/// The clock a sound's card is drawn from, which belongs to the preview loop and not to the
/// media: when the player this app started was started, the second of the file it was started
/// at, where a key has held it, how far a name the card has no room for has been scrolled, and
/// what the card's own controls are saying (see `audio_clock`).
#[derive(Clone, Copy)]
pub(super) struct AudioCardClock {
    pub(super) started: Option<Instant>,
    pub(super) from: f64,
    /// The second of the file a sound is being held at, where a key in the window has paused
    /// one: a player of this app's was ended to pause it, and this is what the card is drawn
    /// at in its place.
    pub(super) paused: Option<f64>,
    pub(super) name_offset: i32,
    /// How far the card's facts line has been scrolled, which is the second line of it a card can
    /// have no room for (see `audio_preview::Card::facts_offset`).
    pub(super) facts_offset: i32,
    pub(super) dpi: u32,
    /// What the card's own row of buttons is saying, read in one look before the media's own lock
    /// is taken rather than from under it (see `pinned_audio_chrome`).
    pub(super) chrome: Option<CardChrome>,
}

/// The file and the display scale a pin is showing, for the work that has to lay its media out
/// again — read in one look so that the lock is not held across it.
pub(super) fn pinned_media_owner() -> Option<(PathBuf, u32)> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    Some((pin.path.clone(), pin.dpi))
}

/// The full pixel height of the display the standing pin is on, which a pinned page of
/// text's font size is a share of (see `TextMetrics::for_screen_height`).
pub(super) fn pinned_screen_height() -> Option<u32> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    Some(pin.screen_height)
}

/// The box a pinned window is standing at, if one is up.
pub(super) fn pinned_window_box() -> Option<(ScreenRegion, i32, i32)> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    let window = pin.window_box();
    Some((
        window,
        (window.2 - window.0).max(1),
        (window.3 - window.1).max(1),
    ))
}

/// The pin's own window, for a road that has no message in hand to name it.
///
/// The handle the window was created into, which is the same one
/// [`PinWindow::hwnd`] reads and the same one `raise_pinned_window` is asked
/// with from the loop's own tick. It is here for the roads that run with no
/// pointer message of their own — a box change and a file step are both the
/// loop's work, and both owe a paint — so the handle they paint through is read
/// rather than carried down from a window procedure that is not on either road.
pub(super) fn pinned_window() -> HWND {
    if pin_is_its_own_window() {
        if let Some(hwnd) = pin_real_window::real_pin_window() {
            return hwnd;
        }
    }

    HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _)
}

/// Whether a pin's window is down — not on the screen at all, or minimized, which is what the Shell
/// leaves of it under the desktop. It is asked by the show itself, which tells a pin standing where the
/// user put it from one being brought back from away, and by the restore's own question about what counts
/// as away for a kind that has no button of Windows to come back by (see `show_pinned_window` and
/// `the_pin_owes_a_show`).
///
/// **Which window is asked is the caller's to get right, and it is the pin's own one**: a picture pin
/// stands in a window of its own and has put the preview's down, so the hover's window answers "down"
/// for the whole life of the pin — and a restore that read it would put the pin up again on every
/// tick, on the one road that exists for a pin the user cannot see (see `pinned_window`). What that
/// costs a wheel is the whole of what it draws: the frames it presents went to the window that is
/// down, and the pin on the screen was moved to the box its state holds and painted there by this
/// restore instead (see `real_pin_window_at`), so each frame of a travel was the frame before it
/// stretched into the box the frame after it asked for (see `render_layered_preview` and
/// `step_pin_zoom`).
pub(super) fn the_pin_window_is_down(hwnd: HWND) -> bool {
    !unsafe { IsWindowVisible(hwnd) }.as_bool() || unsafe { IsIconic(hwnd) }.as_bool()
}

/// **A pin put away as a window comes back as a window, and the pin's state has to follow it.**
///
/// The collapse into the taskbar minimizes the window the pin stands in (see `collapse_pin_to`), and
/// what brings it back is the button Windows draws for that window: no window of this app's is pressed
/// for it, so no press arrives to ask for the pin. What a pin left believing it is away costs is
/// everything a collapse holds back — playback parked, previews held — and the next minimize answered
/// by nothing at all, because the pin is still away as far as the app knows.
///
/// The size is the message rather than the system command, because `SIZE_RESTORED` is what every road
/// that puts a minimized window back leaves: the Shell's own restore of its button, a `ShowWindow` from
/// anywhere, and a `Win`+`D` handing back the windows it took. `WM_SYSCOMMAND` is what some of them send
/// and not what all of them do.
///
/// And the window has to be *on the screen* as well, since a pin put away into the bubble is a pin whose
/// window is hidden rather than minimized: that collapse holds the pin, and only this one is undone by a
/// window coming back (see `the_pin_window_is_down`). The ask this app makes for a window's own minimize
/// is told apart from the Shell's by who asked, because the same call can leave a `SIZE_RESTORED` behind
/// it on its way down (see `the_pin_is_being_put_down`).
///
/// **A window still finishing its restore is the same window coming back, and it is not waited for.** The
/// iconic bit and the size are not one instant: the Shell restores the window a message at a time, and a
/// gate that also asked `IsIconic` here refused the very message it exists for — leaving the pin on the
/// screen and away as far as the app knows, which is the black band with a seek refusing every press and
/// the film coming back only when something else happened to show the window. So the question is whether
/// the window is hidden, and a window the Shell is bringing back answers it the moment it is shown.
///
/// **Asked of both windows a pin can be put away as**, and it is one function because the two roads must
/// not drift: the pin's own window (see `window_proc`) and the film host that owns its chrome, which is
/// the window the Shell's button belongs to on that road (see `pin_film_host`). The host answered
/// nothing here once, and a pin came back onto the screen still believing it was away — chrome refused,
/// drag and resize refused, and every row of its menu answered by a pin that is not there.
pub(super) fn the_pin_came_back(hwnd: HWND, msg: u32, wparam: WPARAM) -> bool {
    if msg != WM_SIZE
        || wparam.0 as u32 != SIZE_RESTORED
        || !pin_is_collapsed()
        || !pin_is_its_own_window()
        || the_pin_is_being_put_down()
        || !unsafe { IsWindowVisible(hwnd) }.as_bool()
    {
        return false;
    }

    ask_pin(PinCommand::CameBack);
    true
}

/// Whether the pin standing is still stood in by the loading frame its take-up gave it: the
/// media in the slot is a wait's, marked by the instant its loading began and by nothing the
/// file itself drew. A real frame — installed, swapped in, or inherited from a hover that had
/// finished — carries no such mark (see `create_loading_media`).
fn pin_awaits_its_first_frame() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().and_then(|media| media.loading_start))
        .is_some()
}

/// Whether the tick is to put a pin's window back on the screen: the pin is up, its window is away, and
/// the user is back in a window rather than looking at the desktop.
///
/// It is the whole of the question the loop's restore asks, gathered here so that the answer has one
/// home: which window is asked (the pin's own, see `pinned_window`), what counts as away, and whether
/// the desktop is still what the user is looking at.
///
/// **And what counts as away is not the same question for the two kinds of window a pin stands in.**
/// A pin that stands in the hover's window is a window this app put on the screen and this app has to
/// put back, so a `Win`+`D` — the Shell minimizing the preview's window with everything else — is the
/// road this restore exists for, and a minimized window is a window to bring up.
///
/// A pin that stands in a window of its own is a window **Windows** keeps: its own taskbar button puts
/// it down and brings it back, `Show Desktop` hands it back with everything else it took, and a press on
/// it is handled by the Shell rather than here. A tick that brought such a window up was a tick that
/// undid every minimize the user asked for — the button could restore and never minimize — and it is
/// asked about the one state Windows has no button for: a window that was *hidden*. Nothing in this app
/// hides a pin's own window while the pin is up (a collapse hides it with the pin's own state, which is
/// read above), so what this answers is nothing at all for the ordinary pin, and the safety net is kept
/// for the day the Shell takes a window off the screen rather than minimizing it.
pub(super) fn the_pin_owes_a_show(hwnd: HWND, foreground: HWND) -> bool {
    if !pinned() || pin_is_collapsed() || unsafe { foreground_is_the_desktop(foreground) } {
        return false;
    }

    // A pin waiting on its hosted film's first frame is hidden on purpose: its window goes up at
    // the handover and on no earlier tick, so the restore leaves it down (see
    // `pin_film_host::settle_pin_handover`).
    if pin_film_host::pin_handover_armed() {
        return false;
    }

    // **A pin still stood in by its loading frame is left down too**: taken away (a `Win`+`D`, a
    // minimize) while its first frame is still loading, bringing it back would stand the
    // stand-in where the frame belongs — so it stays down until the frame lands, and the
    // install that lands it is what shows it (see `take_up_a_cold_pin`).
    if pin_awaits_its_first_frame() {
        return false;
    }

    // **A pin whose chrome is owned by its film host is put down and brought back by its owner.**
    // Windows hides an owned window with the window that owns it and shows it again with it, so a
    // pin the Shell has minimized by the host's own taskbar button is a pin that is down *because*
    // the host is — and a restore here would be this app's window standing over a minimized host,
    // with the film behind it and no button of its own. What brings the pair back is the host's
    // button, which is the Shell's to answer (see `pin_film_host::own_the_pin_window`).
    if pin_film_host::the_pins_chrome_is_owned() {
        return false;
    }

    if pin_is_its_own_window() {
        return !unsafe { IsWindowVisible(hwnd) }.as_bool();
    }

    the_pin_window_is_down(hwnd)
}

/// Whether the pin taken up on a file stands in the pin's own window, decided once at the
/// take-up and written by [`pin_stands_in_its_own_window`].
///
/// **Every kind stands in the pin's own window, and the band's window is a window placed in it.**
/// The browser that draws a document, a specimen or a page of HTML is a top-level window of this
/// app's standing at the pin's content box, in front of the pin rather than behind it (see
/// `place_pinned_siblings`, `Host::put_window`), so the pin's own window — the one Windows
/// activates, lists and gives a button — is the frame that page stands in (see
/// `MediaType::draws_in_a_window_of_its_own`, which stays the answer to whether what fills the band
/// is another window's picture — the question a pin taskbar mirror asks). A film's answer is its
/// live route, so a pin shown a film of another route after the engine row changed is answered for
/// the film it is showing now. The two placeholder kinds — a spinner and the cross a failed file
/// leaves — are not the file, so they ask the file's route instead, as a pin taken up with no kind
/// at all does (see [`a_pin_of_this_file_stands_in_its_own_window`]).
pub(super) fn pin_should_stand_in_its_own_window(kind: Option<MediaType>, path: &Path) -> bool {
    match kind {
        // **A film is drawn through a host of the pin's own, whichever engine plays it** — and the
        // host is only made for a pin that stands in a window of its own, which is this question
        // (see `pin_film_host`). It is asked here because `pin_is_its_own_window` is written after
        // this answer, and a film's host road would otherwise be refused by its own consequence.
        Some(MediaType::Video) => matches!(video_route(path), VideoRoute::Mpv | VideoRoute::Ffplay),
        Some(kind) if !matches!(kind, MediaType::Loading | MediaType::Unplayable) => {
            // A kind that draws its picture in a window of somebody else's — the browser's three,
            // all of them `MediaType::EngineSvg` or `EngineFont` — is still the pin's own window:
            // that window is placed in the pin's band, and the pin's window is the frame around
            // it. A placeholder asks the file's own route instead, as a pin taken up with no kind
            // at all does.
            true
        }
        _ => a_pin_of_this_file_stands_in_its_own_window(path),
    }
}

/// Whether a file whose media is not in hand belongs in the pin's own window.
///
/// A placeholder is still a pin of the file under it, so the file's own route is asked rather
/// than the spinner or the cross. Every route belongs here — a reader of this app's own, a card,
/// the page an engine writes into this app's frame, and the three the browser draws, whose window
/// is placed in the band the pin's own window frames (see `place_pinned_siblings`). A film is the
/// pin's own window where mpv draws it into the pin's own host, and the preview's where FFmpeg's
/// player draws a window of the desktop's; the media engine's film is drawn into this app's own
/// surface like any other frame (see `MediaType::draws_in_a_window_of_its_own` and
/// `pin_film_host`).
fn a_pin_of_this_file_stands_in_its_own_window(path: &Path) -> bool {
    use crate::formats::routing::DrawnBy;

    match HoverFacts::read(path).route.drawn_by {
        DrawnBy::MediaEngine => matches!(
            video_route(path),
            VideoRoute::MediaEngine | VideoRoute::Mpv | VideoRoute::Ffplay
        ),
        DrawnBy::WebView(_) | DrawnBy::Native(_) | DrawnBy::Card | DrawnBy::Nothing => true,
    }
}

/// Whether the pin on the screen is drawn the whole way by this app, and so stands in a window of its
/// own: a window Windows activates on a press, lists in Alt+Tab and gives a taskbar button to.
///
/// Asked of the kind rather than of the setting, because it is what the kind can be: the preview's
/// window is a tool window that never takes the focus, and every kind this app draws the whole way
/// has nothing of anybody else's standing in its band (see
/// `MediaType::draws_in_a_window_of_its_own`).
pub(super) fn pin_is_its_own_window() -> bool {
    pinned() && PIN_IS_ITS_OWN_WINDOW.load(Ordering::SeqCst)
}

/// Whether the pin that is up stands in a window of its own, written where the pin is taken up and
/// cleared where it ends.
///
/// It is a decision taken once, at the take-up, rather than a question asked of the media every time
/// a road wants the window: what is under the pin when it ends is not what it was taken up on, and the
/// window a pin stood in is the pin's own fact rather than the media's.
pub(super) fn pin_stands_in_its_own_window(its_own: bool) {
    PIN_IS_ITS_OWN_WINDOW.store(its_own, Ordering::SeqCst);
}

/// The pin that is up stands in a window of its own: written at the take-up from the kind the pin was
/// taken up on, or from the file's route where the media is a placeholder (see
/// `pin_should_stand_in_its_own_window`).
static PIN_IS_ITS_OWN_WINDOW: AtomicBool = AtomicBool::new(false);

/// Put a pinned window up at the box its state says, painted before it is shown: what a layered
/// window shows between one paint and the next is the surface it already has, stretched into
/// whatever box the window has (see `show_loading_spinner`).
///
/// A pin that is still a bubble has no window to put up. What is behind the bubble is the file the
/// walk reached, installed there *because* the window is away: raising it here would stand a second
/// window beside the bubble standing in for it, and the restore that takes the collapse down is what
/// puts the window up on that file (see `take_up_pinned_window`).
pub(super) unsafe fn show_pinned_window(hwnd: HWND) {
    if pin_is_collapsed() {
        return;
    }

    // **A window put up before the page has been drawn is a window with a placeholder in its band.** What
    // fills a pin's band is the Shell's picture of the page's window, and a source that has presented
    // nothing is drawn as its window's icon — the giant default application pictogram a cold pin of an
    // HTML page or a specimen showed until the browser finally painted. So nothing of the pin goes up until
    // the page is there, and what raises it then is the loop's page road (see
    // `the_pins_page_is_on_the_screen` and `event_loop`'s `pin_page_shown`).
    //
    // A pin already on the screen keeps it: every other caller of this is a walk, a swap, a restore or a
    // band change, and all of them arrive with the window up.
    if !the_pins_page_is_on_the_screen() {
        note_pin_trace!(
            "pin window: waiting for the page of {}",
            pinned_path()
                .as_deref()
                .map(pin_trace::path_name)
                .unwrap_or_else(|| "-".to_string())
        );
        return;
    }

    let Some((window, width, height)) = pinned_window_box() else {
        return;
    };

    let started = Instant::now();
    let mut created_now = false;

    // **The window is asked for, not taken from the caller.** A pin this app draws itself stands in a
    // window of its own — Windows activates it on a press and lists it in Alt+Tab — and the preview's
    // window is put down, because two windows holding the same picture is one picture too many.
    //
    // **But not yet.** The preview's window is what the user is looking at, and it is the only thing of
    // ours on the screen until the pin's has been painted *and* shown: put down first, the row behind
    // them shows through for as long as the paint takes — a scale of the file, a fresh surface and a
    // compositor round trip, one frame to four — which is the blink the hand sees taking a hover into a
    // pin. It is put down at the end of this function instead, once nothing of the file is left for it
    // to explain.
    //
    // Every caller passes the window its own message arrived in, which is the preview's for most of
    // them and the pin's own for the loop's restore — and it is no longer read for a pin that stands in
    // its own window: the answer is the state's, and it is the same answer every other road asks for
    // (see `pinned_window`).
    let hwnd = if pin_is_its_own_window() {
        created_now = pin_real_window::real_pin_window().is_none();
        let Some(hwnd) = pin_real_window::real_pin_window_at(window) else {
            return;
        };

        // The name on the button the window brings is the file's own, so that the Shell's label
        // beside the hover says which file the window is of (see `pin_taskbar_title`).
        pin_taskbar::set_pin_taskbar_title(hwnd);
        hwnd
    } else {
        pin_real_window::hide_real_pin_window();
        hwnd
    };

    // Whether the pin's window is on the screen as this is asked, which is what tells a pin standing
    // where the user put it from one being brought back from away — and it is read before the showing
    // below, since that is the call which puts it on the screen. A window the Shell minimized is a
    // window being brought back as well, which is why the question is `the_pin_window_is_down` rather
    // than the visibility alone (see `the_pin_window_is_down`): a pin minimized away is one to put in
    // front of wherever the Shell left it, not one already standing where the user left it.
    let on_the_screen = !the_pin_window_is_down(hwnd);
    // **A window the Shell minimized is not moved by the call below, and it is the show's own answer to
    // put right afterwards.** `IsIconic` is the state a minimize — the taskbar's button, `Win`+`D` —
    // leaves the pin's own window in, and both `MoveWindow` and `SetWindowPos` are refused while it
    // stands (measured: the rectangle is the minimized one after each, and the window keeps the box it
    // went down in). What the show below restores the window *at* is the box it went down in, so a pin
    // brought back up on a file picked while it was away came up where the file before it stood while
    // the document standing in its band was placed at the file that had just arrived — a page and a
    // band a few hundred pixels apart, and the page the one of the two that was right. So whether the
    // window is really away is read here, and the show's answer is given the box the pin asks for below
    // (see the placement that follows it, which is this read's own).
    let iconic = unsafe { IsIconic(hwnd) }.as_bool();
    if !on_the_screen {
        let _ = MoveWindow(hwnd, window.0, window.1, width, height, false);
    }

    // **The film's window goes where the band it is seen through went — before the paint and the
    // showing, not after.** A pin standing in a window of its own gets a host to put a pinned
    // mpv's picture in, at the band this window is about to be painted around; a pin standing in
    // the preview's has no such band, because the film it shows is a window of FFmpeg's player
    // and it is placed from the outside (see `pin_film_host` and `ensure_video_window_topmost`).
    // A host left by a pin that has just left this window is taken down here rather than waiting
    // for the hide that ends the pin: the file being installed may not be a film at all.
    //
    // **And a film the pin took up from a hover is begun again in that host behind the hover**,
    // rather than left drawing in the top-level window the hover gave it: the relaunch starts the
    // hosted player in the background while the hover stays visible and playing as the placeholder,
    // the pin's window and its strips stay down with the chrome hidden, and the tick's handover is
    // the only visible swap — the pin appearing with the film already drawing, and only then the
    // hover coming down (see `pin_film_host::settle_pin_handover`).
    // **And a film the pin took up from a hover whose player is already in the app's host is
    // promoted rather than begun again.** The host the hover was drawing in becomes the pin's host
    // with the same player, the same source and registration and the same playhead — no freeze, no
    // read back of `time-pos`, no second decode: the host already owns the pin's chrome from here,
    // and the same window keeps the picture (see `pin_film_host::take_up_the_pin_film_host`).
    // Every other take-up from a hover keeps the freeze/relaunch handover below as the fallback.
    let the_hover_host = pin_is_its_own_window()
        .then(pinned_path)
        .flatten()
        .and_then(|path| hover_film_host::the_hover_film_to_adopt(&path));
    let adopts_the_hover_host = the_hover_host.is_some();
    {
        let path = pinned_path();
        let route = path.as_deref().map(video_route);
        note_pin_trace!(
            "take-up path {} own {} adopt_host {} route {:?} host {} pid {}",
            path.as_deref()
                .map(pin_trace::path_name)
                .unwrap_or_else(|| "-".to_string()),
            pin_is_its_own_window() as u8,
            adopts_the_hover_host as u8,
            route,
            pin_film_host::film_host().is_some() as u8,
            VIDEO_PID.load(Ordering::SeqCst),
        );
    }
    unsafe {
        if pin_is_its_own_window() {
            if !adopts_the_hover_host {
                pin_film_host::take_up_the_pin_film_host(None);
                if begin_the_adopted_film_in_the_host() {
                    with_pin(|pin| pin.chrome = PinChrome::hidden());
                    pin_film_host::arm_pin_handover();
                    // **The pin is painted here but shown by the handover**: a first paint that
                    // failed on a window made by this take-up is the one case with no frame to
                    // show under the wait, and the handover's own show paints again (see
                    // `pin_film_host::settle_pin_handover`).
                    render_pinned_preview_at(hwnd, window.0, window.1);
                    return;
                }

                // **A film whose player has not drawn yet is not shown over the desktop.** The
                // band is a hole and the host this take-up has just made has no picture in it, so a
                // pin shown here is the desktop through a pinned window until the player's window
                // is adopted — the case a press made the moment a hover's film appeared. The hover
                // is still the placeholder; the handover shows the pin when the host draws, and a
                // player that never draws goes down the road a dead film does (see
                // `pin_film_host::settle_pin_handover` and `the_pin_is_owed_its_first_picture`).
                if created_now && pin_film_host::the_pin_is_owed_its_first_picture() {
                    with_pin(|pin| pin.chrome = PinChrome::hidden());
                    pin_film_host::arm_pin_handover();
                    render_pinned_preview_at(hwnd, window.0, window.1);
                    return;
                }
            }
        } else {
            pin_film_host::take_down_the_pin_film_host();
        }
    }

    // Promote live hover host BEFORE painting the pin window so film_host() is already live/visible
    // and the single render paints a transparent hit-testable band over it without black or still cover.
    if let Some(host) = the_hover_host {
        adopt_the_hovered_film_in_the_host(host);
    }

    // **A window this show made and could not paint is not shown**: there is no earlier frame of
    // its own to stand in for the surface, so the pin stays down and the tick's own restore asks
    // again rather than standing an empty frame where the hover was (see `the_pin_owes_a_show`).
    // A window already on the screen is shown whatever the paint answered: its last frame is the
    // one the hand sees, and hiding it would be the blink the whole road is for. A window that
    // is down — a cold pin held for its first frame, whatever its paint answered — is the first
    // case with the screen in place of the making: nothing of its own is on it to fall back on,
    // and the surface it holds is the stand-in's, checker and all.
    if !render_pinned_preview_at(hwnd, window.0, window.1) && (created_now || !on_the_screen) {
        return;
    }

    // **A page is a window of its own, and the window the show is about to close over it is not
    // the one that carries it.** Placed here, where the pin's window exists and is still down, so
    // the first composed frame already has the page or its thumbnail in the band rather than the
    // pin's least pixel over the desktop. The call at the end of this function re-points and
    // raises, which is what a page that runs needs after the pin is over it (see
    // `place_pinned_siblings` and `pin_page_thumbnail`).
    if engine_page_in_the_band().is_some() || the_bands_pdf_viewer_is_owed() {
        place_pinned_siblings();
    }

    // Where the pin is owed: the topmost band for a pin that is Always On Top or one that owes the
    // front while it follows the listing (see `pin_holds_the_front`), and the ordinary one for one
    // that owes neither. The second is no raise — `HWND_NOTOPMOST` asks for the place a window
    // already has, and a pin the user can see is standing in it — but it *is* the one thing that
    // takes the topmost band off a window the Shell had been drawing as a hover's.
    //
    // **The band is the pair's, and one window of it asks.** A film's host holds it where the host
    // owns this window, so the film is put in the band with the chrome rather than left behind the
    // program the chrome was about to stand over (see `pin_film_host::place_the_pin_in_the_band`).
    unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, band_place()) };
    let _ = SetWindowPos(
        hwnd,
        HWND::default(),
        window.0,
        window.1,
        width,
        height,
        SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
    );

    // **And a window that was not on the screen is put in front, because the call above leaves it
    // where it is.** `HWND_NOTOPMOST` asks for the place a window already has, and the place a
    // hidden window has is the bottom of the z-order — behind every window opened over it since it
    // went down. A pin restored from the taskbar button or from its bubble came back *behind*
    // whatever the user had been working in, which is not the place a click on that button or on
    // that bubble ever asked for (see `restore_pin`). The raise is its own call rather than the
    // flag above, because the demotion is what a pin that is not Always On Top owes whatever it
    // stands over; and it is asked for of a window that was *off* the screen only, since one that
    // is on it is to be left exactly where the user's own clicks put it.
    // **And a pin that is already on the screen is put in front when the window in front of it is the
    // listing it belongs to.** A pick is made by a click in that listing, so that is where the front is
    // when the new film installs — and nothing on a swap moves the pair: the placement above asks for
    // the band the window already has, which changes no z-order. So the new film appeared *under* the
    // listing the user picked it in. A pin standing over some other program is still left exactly
    // where the user's own clicking put it, which is the reason this raise used to be for a window
    // that was off the screen only (see `take_the_band_and_give_it_back`).
    let the_front_is_the_pin_or_a_listing = {
        let front = unsafe { GetForegroundWindow() };
        front == hwnd || crate::shell::explorer_hook::the_front_is_a_listing()
    };
    if !pin_always_on_top() && (!on_the_screen || the_front_is_the_pin_or_a_listing) {
        // **A pin that follows its listing keeps the band it holds** rather than the flip below: the
        // band is the only order the listing's activation and its own popups cannot be put over, and
        // the placements above have already put the pair in it (see `pin_holds_the_band_to_follow`).
        // **And a band held for a press keeps it too**, whether the press is a pick's or the one an
        // arriving pin is still answering for: the placement above already put the window in the
        // topmost band, and giving it back here would be the first frame in the ordinary band (see
        // `PIN_BAND_HELD` and `hold_the_band_for_the_arrival`).
        if PIN_FOLLOWING_BAND.load(Ordering::SeqCst) || PIN_BAND_HELD.load(Ordering::SeqCst) {
            note_pin_trace!("show: the pin keeps the band it holds over the listing");
        } else if showing_takes_the_band_to_appear(on_the_screen)
            || (on_the_screen && pin_is_its_own_window() && the_front_is_the_pin_or_a_listing)
        {
            // **A pin that is a window is put in front the one way Windows lets a process without
            // the foreground do it: the topmost band, taken and given straight back.** `HWND_TOP`
            // is refused for such a process — the call reports success and the window stays where it
            // was — and the band is what the user sees as "exactly on top of everything" for the
            // moment the window appears, with nothing of the setting left behind it (see
            // `showing_takes_the_band_to_appear` and `take_the_band_and_give_it_back`).
            // **On top of everything the moment it appears, and a normal window from then on:** what
            // is left after the band is given back is a window at the front of the ordinary one, which
            // the next click on another window puts behind it, exactly as any window behaves.
            // `Pin Mode → Always On Top` is still the only thing that keeps a pin over other programs.
            take_the_band_and_give_it_back(hwnd, "the pin appeared");
        } else {
            // The kinds still standing in the preview's window keep the plain raise they have always
            // had: that window is a tool window that never takes the focus, and the press that lands
            // on it is what has already brought it forward (see `pin_is_its_own_window`).
            let _ = SetWindowPos(
                hwnd,
                HWND_TOP,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
            );
        }
    }
    // **The pair's button is written before the show that makes it the pin's window the Shell
    // lists.** A window of a film's pin is owned by the host that carries the film, and while that
    // host is down the chrome is the only window of the pair on the screen — so the bit is asked for
    // here, where the show that reads it is about to be made, and not on a visible window's back (see
    // `pin_film_host::the_button_follows_the_screen`). A pin standing in the preview's window has no
    // window of its own in this pair: its button is the stand-in's, asked for below.
    if pin_is_its_own_window() {
        unsafe {
            let host_is_up =
                pin_film_host::film_host().is_some_and(|host| IsWindowVisible(host).as_bool());
            pin_film_host::the_button_follows_the_screen(host_is_up);
        }
    }
    let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
    note_pin_trace!(
        "show hwnd {:?} handover {} visible {} rect {:?}",
        hwnd,
        adopts_the_hover_host as u8,
        unsafe { IsWindowVisible(hwnd).as_bool() } as u8,
        window,
    );

    // **And a window the Shell had minimized is put where the pin says now that the show has brought it
    // back**, which is the one road a move reaches it on: the restore above lands it at the box it went
    // down in, and the take-up asking for another box is a window and a document that part company (see
    // the read of `iconic` above). The box is written with `SetWindowPos` rather than by a second show,
    // so the window is on the screen while it is placed.
    //
    // **A pin restored into the maximized form is left to the form.** A window put down while it was
    // maximized comes back maximized, and its box is the display's rather than any take-up's: what the
    // take-up asks for is its own ordinary box, and nothing here is a toggle of the form (see
    // `toggle_pin_maximized`, which is the one road that decides one).
    if iconic && !unsafe { IsZoomed(hwnd) }.as_bool() {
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

    // **Where the window really landed**, read back rather than taken from the box that was asked
    // for: the placement above is a request, and what the pin stands at is what Windows reports —
    // which is the whole of what a take-up's own box is read against (see `take_up_pinned_window`).
    if pin_trace::asked() {
        let mut placed = RECT::default();
        // Safety: the window is this app's own, and the rect only reads what Windows keeps of it.
        let _ = unsafe { GetWindowRect(hwnd, &mut placed) };
        note_pin_trace!(
            "pin window: {}",
            pin_trace::a_box((placed.left, placed.top, placed.right, placed.bottom))
        );
        // Said once per show rather than per message: what the pin is standing over after it was put up
        // is the one reading a run has of where the show left it (see `pin_trace::what_is_above`).
        note_pin_trace!("pin above: {}", pin_trace::what_is_above(hwnd));
    }

    // **Nothing in this road asks for the foreground, on any road a pin arrives by.** That is a
    // guarantee rather than a debt with a clock on it: what puts a pin in front is the band, and which
    // band is the setting's to say (see `pin_holds_the_front`, `showing_takes_the_band_to_appear` and
    // `band_place`); the keyboard a pin answers is the press's to give it (see `pin_take_focus`).

    // The pin is painted and on the screen over the host it was given above: the promotion is the
    // visible handover, and the picture never sits behind a pin that has not appeared yet.

    // **And now the hover goes**, painted, shown and settled: from here the pin is what stands in the
    // box, and the window that stood in for it while it was only a hover comes down with nothing left
    // to explain (see the top of this function, which is where it used to go).
    let preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let preview_up = unsafe { preview != 0 && IsWindowVisible(HWND(preview as *mut _)).as_bool() };
    if pin_is_its_own_window() && preview != 0 && preview != hwnd.0 as isize {
        if preview_up {
            // Defer SW_HIDE by 1 frame (~16ms) behind the pin/host so DWM commits the layered
            // pin + WS_CLIPCHILDREN strips before the hover surface disappears.
            let below = pin_film_host::film_host()
                .filter(|host| unsafe { IsWindowVisible(*host).as_bool() })
                .unwrap_or(hwnd);
            schedule_deferred_preview_hide(HWND(preview as *mut _), below);
        } else {
            cancel_deferred_preview_hide();
            forget_layered_surface(preview);
        }
    } else if preview == hwnd.0 as isize {
        cancel_deferred_preview_hide();
    }

    show_pin_taskbar();
    // The persistent `Info Panel` of Pin Mode appears with the pin it belongs to, beside the
    // window that has just been shown and laid out.
    pin_info_panel::sync();

    // What the hand's blink would be measured as, where the trace is asked for: the whole road from the
    // box being read to the pin being on the screen, and whether this take-up is the one that made the
    // window (the first of a run is the slowest). `preview_up` says whether there was a hover under the
    // pin to hand over from at all.
    crate::app::seam::note_a_pin_click(format!(
        "SHOW own {} created {} span {}us box {:?} preview_up {}",
        pin_is_its_own_window() as u8,
        created_now as u8,
        started.elapsed().as_micros(),
        window,
        preview_up as u8,
    ));

    // **A shown engine pin puts its page back last**, whether it was shown by the restore, the
    // taskbar's own button or a box change: the page is a window of its own that the show above
    // does not carry, and one left behind is a band drawn over by whatever raised the pin. Every
    // other kind is placed by the caller that knows what stands in its band (see
    // `place_pinned_siblings`).
    if engine_page_in_the_band().is_some() || the_bands_pdf_viewer_is_owed() {
        place_pinned_siblings();
    }
}

/// How long after a pick a pin keeps answering for the front of its band.
///
/// The pick reaches the loop from the low-level hook *before* the listing's window has seen the
/// click, and a window is activated after the click reaches it — activation being Windows putting
/// that window at the front of the band the pin is in. So the raise a pick makes can be undone by
/// the click that made it, and the pin owes the front for as long as that can still happen: every
/// tick of the grace asks whether it still stands where it was put and raises it again if it does
/// not (see `keep_pin_at_the_front`).
///
/// **The grace is also the clock the hold a press takes runs on.** A press holds the band rather than
/// taking it and giving it straight back — no activation can be put over a topmost window, so the
/// tick the grace would answer on is a tick the user does not see — and the band goes back when this
/// much time has passed since the press, which is the last moment that click can undo anything. Asked
/// of the foreground instead, the release would be made on an answer Windows gives a moment before
/// the window it names has been raised, and the raise it was waiting for would put the listing over
/// the pin (see `PinFrontOwed` and `give_the_band_back`).
///
/// The tick a static pin wakes on is `STATIC_PIN_WAIT_MS`, so the grace has to be several of those
/// rather than the few milliseconds an activation takes.
///
/// shortcut: a window activated later than this after a pick stays over the pin; upgrade if a
/// listing is ever met that takes longer than this to answer a click.
pub(super) const PIN_RAISE_GRACE: Duration = Duration::from_millis(250);

/// How long the band a pin's take-up holds may stay held while the press that made it is still down.
///
/// The grace above covers a click's activation when the click is over by the time this loop reads it,
/// and a mouse pin key is not: the press is counted on the button's own edge, and Explorer's answer to
/// it — the row selected, the listing activated — is dispatched from Explorer's thread whenever that
/// thread gets to it. So the take-up holds the band while the hand is still on the key and begins the
/// grace where the hand lets go (see `the_pin_key_is_down`).
///
/// **The bound is for the release nothing saw.** The hook clears the button's bit on the release it is
/// given, and a release Windows never delivers — the caret taken away mid-click, a hook that was
/// reloaded under the hand — would leave a bit standing and a pin in the topmost band for the rest of
/// its life, with `Always On Top` off. No hand holds the pin key for this long on purpose, and a pin
/// that stays over every program the user works in is the fault this whole hold exists to avoid, one
/// program along.
pub(super) const A_PRESS_BAND_IS_HELD_FOR: Duration = Duration::from_secs(2);

/// Whether no press is holding the topmost band any more, asked of a debt the loop is carrying.
///
/// **The band is what a press holds, and the answer can outlive it**: a debt's `band_until` is the
/// moment a window of this app's may leave the topmost band, while its `until` is how long a click it
/// answers can still be chased afterwards. Everything that asks *may this window be demoted* — a
/// placement's band, the tick's own repair — asks this rather than "is a debt standing", or a band
/// held for a click would keep the pin over every program the user works in for the whole of the
/// answer (see `PinFrontOwed`, `band_place` and `give_the_band_back`).
pub(super) fn the_band_is_nobodys(debt: Option<PinFrontOwed>, now: Instant) -> bool {
    debt.is_none_or(|owed| now >= owed.band_until)
}

/// Whether **every** window of the pin stands over `window`: the chrome, and the window that holds the
/// band where that is another one — a film's host, or a model's.
///
/// **The pair is placed one window at a time**, and the two calls are not atomic: a window the Shell
/// activates between them lands between the pair — the chrome over the listing and the picture under it,
/// which is a pin the user reads the listing through, with a band of Explorer showing where the film
/// should be. Asked of the chrome alone, that state answers "the pin is over the listing" and nothing
/// ever answers for the half that is not (see `pin_film_host::place_the_pin_in_the_band` and
/// `keep_pin_at_the_front`).
///
/// **A listing that is one of the pair's own windows is nowhere to be over**, and the answer is yes
/// for it: a take-up whose foreground was empty or this app's own names the pin as the listing it
/// was pressed in (see `the_listing_a_take_up_was_pressed_in`), and the host stands *over* the
/// chrome, so the walk below reads that pair as one that never came over its listing. What that
/// cost was a chase every tick for the length of the answer, each one taking the topmost band and
/// giving it back — 132 of them in 1.5 s of one take-up's trace, and the desktop through the band
/// while each was in flight.
pub(super) unsafe fn the_pair_stands_over(hwnd: HWND, window: HWND) -> bool {
    let band_holder = pin_film_host::the_pin_window_that_holds_the_band(hwnd);
    if window == hwnd || window == band_holder {
        return true;
    }

    if !unsafe { pin_stands_over(hwnd, window) } {
        return false;
    }

    band_holder == hwnd || unsafe { pin_stands_over(band_holder, window) }
}

/// Whether an update is what brings a put-away pin back up: `Pin Mode → Update Preview → Move To Top`
/// says an update brings the pin in front of the listing it follows, and a pin that is away has no
/// window in any band to bring forward — so the row asks for the pin itself to come back up, and the
/// file the update names is the window coming back rather than one held for the key (see
/// `pin_bubble_pick` and `bring_a_put_away_pin_back`).
///
/// Asked of the pin's own state rather than of the way it was put away, because the two places a
/// collapse can leave a pin — the round bubble on the desktop, and the window Windows minimizes
/// into its own taskbar button — are one fact about the pin (`pin.collapsed`), and a row that
/// reached only one of the two would be a setting the user cannot tell from one that does nothing.
/// Asked of the pin rather than of the kind it is showing for the same reason: the row is about
/// updates, and a pin put away is a pin the user cannot see, whichever kind it is showing.
///
/// The update itself is the two rows read together: the first says the pin follows the file the user
/// picks next, and the second only what it does about being behind — the tray greys the second out
/// while the first is off, and a pick the switch refuses is no update, so a bubble keeps holding its
/// file the way it always has (see `pin_update_enabled`).
pub(super) fn an_update_brings_a_put_away_pin_back() -> bool {
    pin_is_collapsed() && pin_update_enabled() && pin_update_move_to_top()
}

/// Bring a put-away pin back up on the file an update names, and put it in front of the window the
/// file was picked in: the whole of what `Pin Mode → Update Preview → Move To Top` asks of an update
/// for a pin that is away (see `raise_pinned_preview` for the same update's answer to a pin that is
/// up).
///
/// **Asked where the file is on the window, never where it is picked.** An update names a file that
/// nothing has read yet — the read and the decode are a thread's, and a window is painted from the
/// file it holds before it is put up (see `show_pinned_window`) — so a restore answered at the pick
/// puts the window up on the file *before* it and swaps the new one in a tick or more later, which is
/// the flash the user sees between the two images. So `named` is the file the pin must already be
/// showing: the loop owes the return at the pick and answers it in the take-up of the file, where the
/// install has made the named file the pin's own and the media behind it the window's (see
/// `install_pinned_media` and the loop's `PreviewMessage::Pin` arm). A file the pin cannot be shown
/// puts nothing on the window, so it is no file to come back on: the pin stays away until a file it
/// can show arrives.
///
/// **The front comes second, and it is asked for of both kinds of pin.** The restore has to be
/// first: a window that is off the screen has no place in the z-order to be raised from, and what
/// the show leaves is the place the pin went down in — behind everything opened over it while it
/// was away. And the raise is this door's own rather than the show's, because the show brings one
/// of the two kinds of pin forward by itself: a pin that is a window of its own is taken into the
/// topmost band for the moment it appears and the band is given straight back, while the kinds
/// standing in the preview's window are put up with `HWND_TOP` — a place Windows refuses to a
/// process the foreground window is not in, which is every update that arrives while the user is
/// picking in the listing (see `show_pinned_window` and `put_pin_at_the_front`). For a pin of its
/// own the ask is the same band twice in one tick, with no paint between the two calls, and that is
/// the price of one road for both kinds rather than one that quietly comes back behind the listing.
///
/// The keyboard stays in the listing the file was picked in: a pick is one step of a walk with the
/// arrows as often as it is a click, and a restore that took the focus would end that walk at the
/// first file. Nothing of the band is kept either — `Always On Top` is the setting's, and this is an
/// ordinary window from here (see `PinRestore::Update`).
///
/// Answers whether the pin was away and is up now, on `named`: a pin that is up is an update's own to
/// raise and not this road's, one whose row is off is the user's to bring back, and one that is
/// showing another file is a window that would come up on the file before it.
pub(super) fn bring_a_put_away_pin_back(named: &Path) -> bool {
    if !an_update_brings_a_put_away_pin_back() {
        return false;
    }

    // **The file the update names is the file the window must already be showing.** What a window put
    // up before the file is on it shows is the file before it, for as long as the read and the decode
    // take — the flash the user reported between the two images (see the top of this function). The
    // pin's own record is what answers, rather than the caller's word: the install writes the file and
    // the media in one breath, so a pin naming this file is a pin showing it, and a pick that arrives
    // ahead of its own load has nothing here to come back on.
    if pinned_path().as_deref() != Some(named) {
        return false;
    }

    restore_pin(&Win32PinWindow, PinRestore::Update);

    // Safety: asks the desktop about a window of this app's own — where it stands in the z-order,
    // and for the band and straight back out of it — which is the pair of calls every update that
    // finds the pin on the screen already makes.
    unsafe { raise_pinned_preview(pinned_window(), false) };

    !pin_is_collapsed()
}

/// The tray's `Restore Pin Mode` row was clicked: bring the pin that is up back over everything,
/// whatever state it is in (see `PreviewMessage::PinRestore`).
///
/// **Two states, and the row answers both**, because the row says what it says — the pin is the
/// window the user wants to see, so it is put in front of them and given the keyboard:
///
/// - **Away as its bubble or in the taskbar.** That is a collapse, and the road back from one is the
///   road a press on the stand-in takes: the bubble goes, the window comes back at the box it went
///   down in, the film and the page come back with it, and the front and the caret follow (see
///   `restore_pin` and `PinRestore::Pressed`). A row is a press of this app's own, which is the one
///   thing that says which window the user means — so it takes that road rather than the update's.
/// - **Up and behind, or up and out of sight.** `Show Desktop` takes the pin's own window down with
///   every other one, and a pin whose chrome is its film host's goes down with the host: a raise of
///   a window that is not on the screen is a window that stays where it is, so it is shown first
///   (see `the_pin_window_is_down` and `show_pinned_window`). What is left is the front and the
///   keyboard, which is the pair every press on the pin itself asks for (see `pin_take_focus`).
///
/// **Nothing here ends a pin or changes what it shows.** The file, the playhead and the box are the
/// ones the collapse or the Hide left, and a pin that was never away is not laid out again.
pub(super) fn restore_the_pin_from_the_tray(window: &dyn PinWindow) {
    if !pinned() {
        return;
    }

    // Asked before anything is put back, because the restore is what takes the collapse away: a
    // window this road put up itself is not one the collapse's own road is owed for.
    if pin_is_collapsed() {
        restore_pin(window, PinRestore::Pressed);
        return;
    }

    let hwnd = pinned_window();
    if hwnd.is_invalid() {
        return;
    }

    // Safety: every handle below is one of a window of this app's own, and every call on one only
    // asks it to be up, to be placed, or to hold the keyboard.
    unsafe {
        if the_pin_window_is_down(hwnd) {
            show_pinned_window(hwnd);
        }

        // The film comes back live rather than as the still the Shell cached of it, whatever put
        // the pair down (see `pin_film_host::bring_the_film_back`).
        pin_film_host::bring_the_film_back();
        place_pinned_siblings();

        pin_take_focus(hwnd, window);

        // And the front, where a window that holds the topmost band already needs nothing more: an
        // ordinary window is brought forward by the activation above, and one the desktop refused
        // that activation — this app's own menu held the input for too long, or the grant the row
        // asked for was spent before the message landed — comes forward by the band, which no
        // refusal reaches (see `take_the_band_and_give_it_back`).
        if !pin_always_on_top() && GetForegroundWindow() != hwnd {
            take_the_band_and_give_it_back(hwnd, "the tray's Restore Pin Mode row");
            place_pinned_siblings();
        }
    }
}
/// Put a pinned window at the top of the band it is allowed to stand in, without taking the
/// keyboard and without moving it: what a preview update owes the user when the pin was behind the
/// listing they picked the file in (see `Pin Mode → Update Preview → Move To Top`).
///
/// The switch is read here rather than in the raise itself, because a press on the pin owes the
/// raise whatever the switch says about updates (see `put_pin_at_the_front`). A pin that is put away
/// has no window to raise and is left alone, and so is one whose row is switched off — the row's own
/// answer for a pin that is away is to bring it back up first, which is the other door and not this
/// one (see `bring_a_put_away_pin_back`).
///
/// **`keep_the_band` is the pick's press asking for the band to be held rather than given back**, and
/// it is the one thing a raise can be asked for that a later window can undo. A press is read off the
/// hook *before* the click reaches the listing, and the activation that click ends in is the listing
/// put in front of the ordinary band — over the pin the press just raised, for as long as it takes this
/// loop to answer, which is the flash the user sees between picking a file and the pin following it. A
/// window in the topmost band is not one an activation can be put over, so the band is held across that
/// one click and given back when the grace the press begins has run out — never on the foreground's word,
/// which Windows gives before it raises the window it names (see `keep_pin_at_the_front`). Nothing of it
/// is held past that grace, and no road that ends the grace leaves it held (see `give_the_band_back`).
///
/// **Only a pin that is a window of its own has a band to hold**, so a stand-in kind's raise is the
/// band taken and given straight back whatever `keep_the_band` says: the stand-in kinds have no window
/// of their own to be put over the listing, and their front is this app's place for them rather than a
/// band Windows could keep (see `put_pin_at_the_front`).
pub(super) unsafe fn raise_pinned_preview(hwnd: HWND, keep_the_band: bool) {
    if pin_is_collapsed() || !pin_update_move_to_top() {
        return;
    }

    // **A pin that is a window of its own is brought forward the one way Windows lets it be.** The
    // update arrives while the user is working in the listing, so the listing is the foreground window
    // and `HWND_TOP` is refused to this process — the pin would stay exactly where it was, behind the
    // listing it follows. The band is not refused, and it is given straight back: the pin comes over
    // everything the update would have left it behind and is an ordinary window from then on (see
    // `take_the_band_and_give_it_back`). Asked only where Windows has not already answered — a press
    // that activated the pin is the pin already in front, and a band taken over it is a band the user
    // sees change for nothing.
    if pin_is_its_own_window() {
        if !pin_always_on_top() {
            if keep_the_band {
                // **Taken and not given back**, because the press that asks for this has a window still
                // to come over it: the listing's activation, which no ordinary band can be kept in front
                // of. The window is already where the user's pick is to be seen, so this is not a raise
                // a band is owed for — it is the front kept for the one moment it can be taken away.
                if !window_holds_the_topmost_band(hwnd) {
                    // The hold is the band, and it is taken as the pair's: a desktop that answers a
                    // band as made and has not made it is asked again inside the helper (see
                    // `pin_film_host::place_the_pin_in_the_band`).
                    unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST) };
                }

                // Said out loud as well as done, because the window is placed again before the click it
                // is held for has landed: the pick's own show asks `band_place`, and an answer from the
                // setting alone is the band given back a few milliseconds too early (see
                // `PIN_BAND_HELD`).
                PIN_BAND_HELD.store(true, Ordering::SeqCst);
            } else if GetForegroundWindow() != hwnd {
                take_the_band_and_give_it_back(hwnd, "a preview update");
            }
        }
        // The band is the band of every window of the pin's, so what stands in it is placed again
        // after the raise: a page the engine draws holds the band itself and is left behind by a
        // raise of the pin alone (see `place_pinned_siblings`).
        place_pinned_siblings();
        return;
    }

    put_pin_at_the_front(hwnd);
}

/// Put a pinned window at the front of the band it is allowed to stand in, without taking the
/// keyboard and without moving it.
///
/// **`HWND_TOP` cannot do this, and asking for it is a call that answers nothing.** Windows will not
/// let a window of a process that is not in the foreground stand over the window that is: the pick
/// arrives while the user is clicking in the listing, so the listing's window is the foreground one
/// and the place asked for is refused, leaving the pin exactly where it was. The topmost band is
/// not subject to that — a topmost window stands over the foreground window by definition — so the
/// raise is made there and given straight back. `HWND_NOTOPMOST` puts the window above every
/// non-topmost window and behind the topmost ones, which is the front of exactly the band a pin
/// that is not Always On Top belongs in, reached in a way the foreground window cannot refuse. A
/// pin that *is* Always On Top keeps the band it is in and its raise is the one call.
///
/// **A press is the other caller, and the refusal above is the whole of why it is.** A press on the
/// pin asks Windows for the foreground, and Windows refuses that to a process whose windows another
/// window in front has put it behind — which is exactly the press that matters: the first one after
/// the user has clicked anything else. The keyboard still arrives (`SetFocus` is refused only while
/// the window is `WS_EX_NOACTIVATE`, see `pin_take_focus`), so the pin reads as focused while the
/// window it is in stays behind the one that was pressed before it, and the press looks unanswered.
/// The band-and-back raise is not refused, so it is what answers a press.
///
/// The keyboard is left where the user is working, which is the half of a keyboard walk a raise that
/// took the focus would break, and the window is left where they put it: neither call moves it.
///
/// What stands in the pin's band is somebody else's window and is brought along with it, so the
/// raise is a whole preview rather than a caption over whatever happened to be behind it.
pub(super) unsafe fn put_pin_at_the_front(hwnd: HWND) {
    note_the_place(hwnd, "raise");
    // **A pin that is a window and already holds the foreground is in front.** The press that asks
    // for this has activated the window it landed on, and a window Windows has activated is the one
    // in front of the ordinary band: taking the topmost band and giving it back would be a second
    // answer to a question already answered, and the band it took is a flicker the user sees.
    //
    // A pin that is a window and does *not* hold the foreground is the case this whole road exists
    // for, and it is the ordinary one: a pick or a preview update arrives while the user is clicking
    // in the listing, so the listing is the foreground window and the pin is what is to be brought in
    // front of it (see `raise_pinned_preview`). Asking about the foreground rather than about the kind
    // of window is what makes both roads right with one question.
    // **A pin that is a window is left to Windows** - activated by the press that lands on it, and
    // with no band to take here for it: a press that lands on the pin is the pin already in front, and a
    // press that names no file is answered by the lowering rather than by this road (see
    // `lower_pinned_preview`). Everything below is the stand-in the kinds still standing in the preview's
    // window need, because a window the Shell does not own is never raised by a click.
    if pin_is_its_own_window() {
        // **A press on a running page is a press on the page, and the page is a window of its own in
        // front of the pin.** Windows activates the pin from that click, but with `Always On Top` off the
        // pair is behind whatever was in front, and the pin comes forward only by the band a process
        // without the foreground can take (see `take_the_band_and_give_it_back`). The page is then placed
        // last so it ends above the raised pin, which is the only order that leaves both the chrome and
        // the page on top.
        //
        // **Every other own-window kind is left to Windows**: the press that lands on it activates it, and a
        // page the pin draws is the pin's own point to win (see `a_running_page_holds_the_band`,
        // `paint::a_pages_band_is_hit_testable`).
        if a_running_page_holds_the_band() && !pin_always_on_top() && GetForegroundWindow() != hwnd
        {
            note_the_place(
                hwnd,
                "raise: a running page takes the band and gives it back",
            );
            take_the_band_and_give_it_back(hwnd, "a press on a running page");
        } else {
            note_the_place(hwnd, "raise: left to Windows, a press activated it");
        }

        // What stands in this window's band is placed again after the raise: a page that runs is a window
        // of its own in front of the pin, so raising the pin alone leaves the page where it was — over the
        // listing, or under the window that has just gone over both (see `place_pinned_siblings`).
        place_pinned_siblings();
        return;
    }

    // A pin that owes the front *holds* the topmost band rather than taking it and giving it back:
    // the band is the half of this that the listing's activation cannot undo, and it is kept until
    // the user's own press gives it back (see `pin_holds_the_front`, `lower_pinned_preview`). What
    // stands in the pin's band is put in it too, in the order `place_pinned_siblings` asks for.
    //
    // **A pin that follows the listing holds it the same way**, and for the same half: a band taken
    // and given straight back leaves an ordinary window, which the tooltip Everything draws over a
    // row's text — that program's own topmost popup — and the activation the click ends in are both
    // put over a tick later (see `pin_holds_the_band_to_follow`). The decision is written down here
    // rather than asked again by every placement in between (see `PIN_FOLLOWING_BAND`).
    if pin_holds_the_band_to_follow() {
        PIN_FOLLOWING_BAND.store(true, Ordering::SeqCst);
    }
    if pin_holds_the_front() {
        note_the_place(hwnd, "raise: the band is kept over the listing");
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST) };
        place_pinned_siblings();
        settle_pinned_mpv_ontop();
        return;
    }

    // Taken and given straight back: the band is the only way to the front of the ordinary one for a
    // window this process cannot ask the foreground for (see `take_the_band_and_give_it_back`).
    note_the_place(hwnd, "raise: the band taken and given back");
    take_the_band_and_give_it_back(hwnd, "a press");
    place_pinned_siblings();
}

/// Say where a pin was put and why, where `RHP_SEAM_TRACE` asks for it: a raise and a lowering are two
/// windows' order, and the reason one did **not** happen is the half of it nothing else writes down (see
/// `put_pin_at_the_front` and `lower_pinned_preview`).
fn note_the_place(hwnd: HWND, what: &str) {
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: pin {} {what}", hwnd.0 as isize);
    }
}

/// Put a pinned window back where the user's own clicks had it: behind the window the press was
/// made in, and out of the topmost band a pin that owes the front stands in.
///
/// The window the press was made in is handed in as the place to go behind, rather than a band:
/// `HWND_NOTOPMOST` would put the pin at the top of the ordinary band, which is where the window it
/// is to go behind already is, so the place is the one directly below the window the press landed
/// in. That window and not the foreground one, which is still the window the user came from while
/// the click that made the press has not been dispatched yet — and a pin put behind the window the
/// user came from is a pin left over the one they are looking at. `window` is handed in rather than
/// read here for the same reason `keep_pin_at_the_front` takes it: the caller knows the moment the
/// press was read, and a test can name a window of its own. An invalid window is no place at all:
/// the band is still taken away.
///
/// **The band is left before the place is asked for.** A topmost window cannot be put under an
/// ordinary one, so a pin that holds the topmost band is first put back in the ordinary band and
/// only then placed below the window. `HWND_NOTOPMOST` alone would be the pin coming back to the
/// front of the ordinary band, which is over the very window it is to go behind.
///
/// A pin that is Always On Top has no ordinary band to go back to and keeps the one it is in, and
/// a collapsed pin is in no band at all: both are left alone. **`Move To Top` has no say here**:
/// that row only asks whether an update raises the pin, and a pin with it off is an ordinary window
/// that still goes behind the window a press landed in (see `a_pin_follows_the_listings_picks` for
/// the press road's half of the same setting). So is a pin that already stands behind the window,
/// and one whose window is the pin itself — a press on the pin is not a press in the listing.
///
/// What stands in the pin's band is somebody else's window — a film, or a page the engine draws
/// in — and it goes under the pin rather than staying where it was: a window left over the listing
/// is the pin's picture floating over it with no caption, and one the band is being taken from is
/// the same window over the listing the pin just went behind. A film is moved by the placement that
/// already inserts it below the pin (see `player_insert_after`), and is taken out of the topmost
/// band first where it holds one; a page is put there here as well, because the engine's own
/// placement is a message away and a page left in front of the listing for the length of it is the
/// picture floating over the window the pin went behind. **A page is put in front of the pin rather
/// than behind it**, so the window it goes under is the same one the pin went under and not the pin
/// itself (see `Host::put_window`). The next raise puts both where the band asks for them again
/// (see `place_pinned_siblings`).
pub(super) unsafe fn lower_pinned_preview(hwnd: HWND, window: HWND) {
    // **A pin that is a window of its own is put behind by this road too, and here is why the Shell
    // cannot be the one to do it.** The Shell puts an ordinary window behind the one a click activates,
    // but a click in the window that is *already* active reorders nothing — and Explorer is the
    // foreground window while the user works in it, so a press on its toolbar, its tree or the gap
    // between its rows left the pin standing over the listing it follows. The press names no file, and
    // the pin goes behind the window it was made in. That is recoverable rather than final: the pin's
    // own window is one a click may activate, so a click on the pin brings it back (see
    // `pin_set_focusable`).
    // **A press that named no file ends the band a press took**, and the pin goes behind the window it
    // was made in exactly as one that follows nothing: with `Always On Top` off, a pin over the listing
    // the user is working in is the one thing the setting must never mean, and this press is the road
    // that says so. What is kept here is the setting's band alone (see `pin_holds_the_band_to_follow` and
    // `settle_the_following_band`, which is the same band given back on the press's own clock).
    // **`Move To Top` is not asked here**: the press road already keeps a file press in a followed
    // listing from asking for a lowering (`PIN_FOLLOWS_THE_LISTING` is about `Update Preview`), and a
    // press that named no file or landed outside that listing lowers an ordinary pin whatever the row
    // says (see `a_pin_follows_the_listings_picks`).
    if pin_is_collapsed() || pin_always_on_top() {
        note_the_place(hwnd, "lower: kept where it is by the settings and its box");
        return;
    }

    PIN_FOLLOWING_BAND.store(false, Ordering::SeqCst);

    if window == hwnd {
        note_the_place(hwnd, "lower: the window asked for is the pin itself");
        return;
    }

    // **The window a press was made in is the frame the press landed in.** A click inside a listing
    // is a click on a child of it, and a placement asked to put a window behind a child is a call the
    // desktop does nothing with — the pin stayed over the listing the press was made in, which is the
    // fault this road exists to answer (see `window_classes::the_frame_of`).
    let window = crate::shell::window_classes::the_frame_of(window);

    // A band held for a press is given back by this road whatever comes of the lowering, because a press
    // that named no file has ended the answer the band was kept for — and every placement after it asks
    // the setting again (see `PIN_BAND_HELD`).
    PIN_BAND_HELD.store(false, Ordering::SeqCst);

    let topmost = window_holds_the_topmost_band(hwnd);

    // A topmost window — the taskbar, a tooltip, another app's own band window — is not a place to
    // go behind: a pin put under the taskbar is a pin over every ordinary window, which is the
    // listing it was meant to go behind. The window to go behind is then the front-most ordinary
    // one, which is the window the user is working in.
    let pressed_topmost = !window.is_invalid() && window_holds_the_topmost_band(window);
    let place = if pressed_topmost {
        front_ordinary_window(hwnd)
    } else {
        window
    };

    if !topmost && !pressed_topmost && (place.is_invalid() || !pin_stands_over(hwnd, place)) {
        // Already behind it, or with no window to go behind at all: there is no band to give back,
        // and asking for the front of the ordinary one would be the pin coming back over the
        // listing by the road this is meant to take it away by.
        //
        // **No window is the desktop's, and it is no place.** The tick hands it in as no window rather
        // than as the desktop's own handle, whose bottom is below the wallpaper: a pin put there is a pin
        // nobody can click back (see `event_loop`). So the press asks for nothing that is about a place,
        // and the front a pick owed ends here instead — a front left owed is a grace ticking to undo a
        // press that has already been answered.
        PIN_FRONT_OWED.store(false, Ordering::SeqCst);
        note_the_place(hwnd, "lower: already behind it, or no window to go behind");
        return;
    }

    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    note_the_place(hwnd, "lower: going behind the window the user is in");
    // The band is left before the place is asked for, and both are asked of the window of the pair
    // that holds it: Windows carries the chrome with the host that owns it, so a pin put behind this
    // window is the film and the chrome together rather than a chrome behind it and a film over it
    // (see `pin_film_host::place_the_pin_in_the_band`).
    if topmost {
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_NOTOPMOST) };
    }

    if !place.is_invalid() {
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, place) };
    }

    let kind = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type));
    match kind {
        Some(MediaType::Video) => {
            // A film that held the topmost band — the player's own `--ontop`, or the band the pin
            // owed — is taken out of it before it is put under the pin: the place below an ordinary
            // pin has no topmost window in it, and a film left in the band is the picture floating
            // over the listing the pin just went behind.
            let film = VIDEO_HWND.load(Ordering::SeqCst);
            if film != 0 {
                let film = HWND(film as *mut _);
                if window_holds_the_topmost_band(film) {
                    let _ = SetWindowPos(
                        film,
                        HWND_NOTOPMOST,
                        0,
                        0,
                        0,
                        0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                    );
                }
            }
            place_pinned_siblings();
            settle_pinned_mpv_ontop();
        }
        Some(MediaType::EngineSvg) | Some(MediaType::EngineFont) => {
            let page = webview_preview::showing_hwnd();
            if page != 0 {
                let page = HWND(page as *mut _);
                if window_holds_the_topmost_band(page) {
                    let _ = SetWindowPos(
                        page,
                        HWND_NOTOPMOST,
                        0,
                        0,
                        0,
                        0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                    );
                }
                // Below the same window the pin went below, and asked for after it: inserting a
                // window directly below `place` puts it directly above the pin, which is where a
                // page stands. Below the *pin* would be the page blended through the band's hole —
                // the black a browser's surface pays for standing behind a layered window (see
                // `Host::put_window`).
                if !place.is_invalid() {
                    let _ = SetWindowPos(
                        page,
                        place,
                        0,
                        0,
                        0,
                        0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                    );
                }
            }
        }
        _ => {}
    }
}

/// The pick a pin still owes the front for: when its grace runs out, and the listing the click that
/// made it was in.
///
/// The listing travels with the grace rather than being read off the foreground on the tick, because
/// the two are different windows and the answer is about the first one. The foreground is whatever
/// the user has just moved to: another program where they went elsewhere, another folder window
/// where they picked a second listing — and a pin raised over either is a pin with `Always On Top`
/// off standing over a window the user chose, which is user story 10 exactly. Read where the press
/// is, the window is the one the click landed in, and the click is what the raise answers for (see
/// `PIN_RAISE_GRACE` and `keep_pin_at_the_front`).
///
/// **The band the press holds while this is owed is the grace's to give back, not the answer's.**
/// What is owed is a front, and with the listing's activation still on its way the band is the only
/// place a front can be kept; so the pick holds it, every road that ends the answer gives it back,
/// and no road that ends it leaves it held (see `give_the_band_back`). The band's own deadline is the
/// press's and is never extended, so a file that outlasts this grace is answered by a pin that is no
/// longer over every program the user works in.
#[derive(Clone, Copy)]
pub(super) struct PinFrontOwed {
    /// When the answer is no longer owed: set by the press, and moved on by every update that reaches
    /// the window late (see `extend_pin_front_owed`).
    pub(super) until: Instant,
    /// When the band the press took goes back: set by the press too, and **never moved on**. A file's
    /// read can outlast the grace it was picked in, and the answer owes the pin a front for as long as
    /// that takes — but the band is the answer's answer, not the file's, and a hold that followed the
    /// hand through a folder would be the pin over every program the user works in for as long as they
    /// kept stepping (see `keep_pin_at_the_front` and `give_the_band_back`).
    pub(super) band_until: Instant,
    pub(super) listing: HWND,
    /// Whether this debt is the hold an arriving pin begins — the long clock of
    /// `A_PRESS_BAND_IS_HELD_FOR` — rather than a pick's own grace (see `the_arrival_debt_at`).
    ///
    /// A pick's press never shortens the arrival hold while it runs: the press that raised
    /// the pin and the pick it follows can share one hand (see `the_picks_press_debt_at`).
    /// A press that names no file ends it like any other debt, so the pin goes behind the
    /// listing the press was made in (see `PreviewMessage::PinNoPick`).
    pub(super) arriving: bool,
}

/// Ask the grace a pick began to last another `PIN_RAISE_GRACE` from now, where the file it was
/// raised for has only just reached the window: the read and the decode can outlast the grace the
/// press began, and the click that answers for the listing may still be on its way (see
/// `keep_pin_at_the_front`).
///
/// A grace that is not owed is not begun here. An update with no press behind it — a file walked to
/// with the keys, a hover where `Pin Mode → Update Preview → On Hover` asks for one — is a pick no
/// click is to undo, and the raise the update makes stands on its own.
///
/// **The answer is extended and the band the press held is not.** What a late file asks for is another
/// grace to be answered in; the front the press kept belongs to the click, and letting an update move it
/// would make the pin over every program the user works in for as long as files kept being stepped
/// through (see `PinFrontOwed`).
pub(super) fn extend_pin_front_owed(owed: &mut Option<PinFrontOwed>) {
    if let Some(owed) = owed.as_mut() {
        // **A clock is only ever moved on.** An arrival's `until` is the long hold of
        // `A_PRESS_BAND_IS_HELD_FOR`, and a file that lands while it runs must not cut it down to a
        // pick's grace: the click the hold answers for can still be on its way (see `PinFrontOwed`).
        owed.until = owed.until.max(Instant::now() + PIN_RAISE_GRACE);
    }
}

/// The window a pin's take-up was pressed in, as far as Windows will say: the foreground window when that
/// is somebody else's, and the pin's own when it is not.
///
/// **Why the foreground is not read directly.** A take-up's press is read the instant the hook sees it, and
/// the listing is mid-activation at that instant: a mouse press on a row leaves Explorer with *no*
/// foreground window at all for a moment, which is a handle nothing can walk from. Armed on that, the debt
/// the take-up owes is one `keep_pin_at_the_front` drops on its first tick as a listing that is no longer a
/// window — the band goes back ahead of the very activation it was taken for, and the pin lands under the
/// listing it was just taken up over. Measured over seven take-ups of one session: the four whose press was
/// read with no foreground window at all landed behind, and the three whose press was read with
/// `CabinetWClass` in hand stayed in front — the same file, the same listing, one race.
///
/// **The pin's own window stands in for a listing nothing named.** `where_the_band_goes_back` reads it as
/// nowhere else to go, so the band goes back to the front of the ordinary one — which is where a pin that has
/// just come up belongs — and the walk has no listing to chase through, so nothing is raised over a window
/// the press was not made in (see `PinFrontOwed`).
pub(super) fn the_listing_a_take_up_was_pressed_in(pin: HWND) -> HWND {
    let foreground = unsafe { GetForegroundWindow() };
    if foreground.is_invalid() || unsafe { foreground_is_ours(foreground) } {
        pin
    } else {
        foreground
    }
}

/// Answer, on each tick of the grace a pick began, for the front of the pin's band: hold the band a pick's
/// press took until the grace it began has run out, and leave the pin where the answer belongs when it does
/// — over the listing the click was made in, or behind the window the user moved to instead (see
/// `PIN_RAISE_GRACE`, `where_the_band_goes_back` and `give_the_band_back`).
///
/// Nothing is asked once the grace has run out, and nothing of a pin that already stands where it was put — a
/// tick costs the walk from that listing up to the pin and no more, which is a handful of calls rather than a
/// reorder of the desktop. The listing is the one the owed answer carries rather than one read here, so the
/// walk is asked of windows a test can make (see `PinFrontOwed`) — and `foreground` is the window the user is
/// in, handed in for the same reason: a test process cannot make its own window the foreground, and the
/// question the release is made on is whether that window is the listing.
pub(super) unsafe fn keep_pin_at_the_front(
    hwnd: HWND,
    owed: &mut Option<PinFrontOwed>,
    now: Instant,
    foreground: HWND,
) {
    let Some(PinFrontOwed {
        until,
        band_until,
        listing,
        ..
    }) = *owed
    else {
        return;
    };

    // **Nothing of the answer outlives the click.** What is owed here is the front of one pick: the band
    // is held across the click that made it and given back on the press's own clock, never past the grace,
    // and once the grace has run out — or a press that named no file has given the front back — nothing
    // asks again (see `PIN_FRONT_OWED`, `raise_pinned_preview` and `give_the_band_back`).
    //
    // **The chase is what is left of the grace once the band is out of it.** A raise is made where the
    // pick arrives and the click that made it reaches the listing *after* that: the window the click
    // landed in is activated a moment later, which is that window put over the pin again. A pin that is a
    // window of its own is over it from that raise until `band_until` — the band leaves no window above it
    // to be activated over (see `PIN_BAND_HELD`) — so the chase is the stand-in kinds' answer, and the
    // answer of a real pin whose band was given back ahead of its clock (see
    // `a_pick_chases_the_listing_when_the_activation_lands_after_its_raise`). Every raise the chase makes
    // keeps the band only if one is still held, and takes and gives it back otherwise.
    //
    // A pin that no longer owes the front has given it back: a press that named no file is the
    // pin's own answer, and a raise here would be the grace putting it back over the listing the
    // press just took it behind — the pin fighting the hand that moved it. That road's raise goes behind
    // the window the user is in whether or not it is the listing, which is the one thing it differs in
    // from every other road out of the grace (see `where_the_band_goes_back`).
    //
    // **The debt is what is asked, not the band.** A pick arms `PIN_FRONT_OWED` and a press that names
    // no file clears it, and that flag is the whole of the promise this grace is; the band is the
    // setting's and answers "no" with `Always On Top` off, which is every pin this grace exists for.
    // Asked of the band, the grace ended on its first tick and the click that made the pick — reaching
    // the listing *after* the raise, and activating it — was left to undo the pin's answer: the pin
    // went back behind the listing it had just been raised over, which is the fault the user reported
    // twice ("we have the same problem just like in fake windows").
    if !PIN_FRONT_OWED.load(Ordering::SeqCst) {
        *owed = None;
        give_the_band_back(hwnd, foreground);
        return;
    }

    // A grace that has run out, and one whose listing is no longer a window, are both answers this debt
    // has nothing left to ask for — and a band held for it is given back here rather than left to the
    // tick's own repair, since the repair has no way of knowing where the user is (see
    // `give_the_band_back`).
    if now >= until {
        *owed = None;
        give_the_band_back(hwnd, where_the_band_goes_back(foreground, listing));
        return;
    }

    // A listing that is no longer a window is a pick nothing more can happen to: the folder was
    // closed inside the grace, and the activation that was to land is gone with it. So the debt goes
    // with the window. The walk cannot answer for it either — `pin_stands_over` reads a window that
    // is gone as one the pin does not stand over, since nothing above it ever reaches the pin — and
    // asking it would raise the pin over whatever window the user had moved to instead, which is the
    // one thing `Always On Top` off must never do (see `PinFrontOwed`).
    if !IsWindow(listing).as_bool() {
        *owed = None;
        give_the_band_back(hwnd, where_the_band_goes_back(foreground, listing));
        return;
    }

    // **The band goes back on the press's clock, and nowhere else.** The last moment the click that made
    // the pick can undo anything is a moment the press's grace covers, and asking the foreground whether
    // the click has landed is a question Windows answers a moment too early: the activation sets the
    // foreground before the window it names has been raised, so a release made on that answer could be
    // undone by the raise it was waiting for — Explorer over the pin, which is the flash this exists to
    // keep from being possible at all (see `PIN_BAND_HELD`).
    //
    // What is left at that moment is exactly the front the pick was owed. The user is in the listing the
    // click activated, and `HWND_NOTOPMOST` puts the pin at the front of the ordinary band, which is over
    // that listing: the band the press asked for and the activation that followed it settle into one
    // window over the file the user picked, with nothing between them for the user to see. Anywhere else
    // — the user moved to another program inside the grace — the pin goes behind the window they are in,
    // which is what the setting asks of a pin left over somebody else's (see `give_the_band_back`).
    //
    // The answer goes with the band, for a pin that is a window of its own: the front it owed *was* the
    // band, and a chase after it would be the pin put over a listing by a raise taken and given straight
    // back — the very shape of the fault. The stand-in kinds have no band to hold and keep the chase they
    // always had (see `PIN_RAISE_GRACE`).
    // **The answer goes with the band, where there is a band to go with.** A band the desktop answered as
    // made and did not make (see `raise_pinned_preview`) is no band this release can give back: the
    // placement below is a no-op on a window that never left the ordinary band, and dropping the answer
    // here would be a pin left behind the listing it followed — the very fault, on the one road the take
    // is not trusted. What is left there is the stand-in kinds' road, the chase, which is bounded by the
    // answer's own clock and reaches this branch again a tick later.
    if pin_is_its_own_window() && now >= band_until {
        let band_was_the_desktops = window_holds_the_topmost_band(hwnd);
        give_the_band_back(hwnd, where_the_band_goes_back(foreground, listing));
        // **The band's clock and the answer's are two clocks, and the answer's can be the longer one.**
        // For a pick they are the same moment and nothing here changes. For a pin taken up by a mouse
        // press they are not: the band is what a click landing before its release cannot undo, and what
        // is left of the answer is the chase below — a listing Explorer activates *after* the band went
        // back is a window put over the pin with nothing of this app's standing between them (see
        // `A_PRESS_BAND_IS_HELD_FOR`). Nothing of it outlives the answer's own clock: `until` ends the
        // debt two paragraphs down.
        if now >= until && (band_was_the_desktops || unsafe { the_pair_stands_over(hwnd, listing) })
        {
            *owed = None;
            return;
        }
    }

    if !unsafe { the_pair_stands_over(hwnd, listing) } {
        // The one line that says a click was dispatched late enough to be chased: what the pair is
        // under, read off the z-order rather than inferred (see `pin_trace::what_is_above`).
        if pin_trace::wanted() {
            note_pin_trace!(
                "chase: pair under the listing above={} listing={}",
                pin_trace::what_is_above(hwnd),
                pin_trace::window_name(listing)
            );
        }
        raise_pinned_preview(hwnd, PIN_BAND_HELD.load(Ordering::SeqCst));
    }
}

/// Where the band a pick's press held goes back to: the pin's own front when the user is in the listing the
/// click was made in, and behind the window they moved to when they are anywhere else.
///
/// **The two are one answer, not two roads.** The front of the band is where `HWND_NOTOPMOST` leaves a window
/// anyway, and it is the answer for the listing because the pin is meant to stand over the file the user picked
/// while they go on working in that listing — so releasing the band onto the user's own listing is not the pin
/// going behind what it followed, it is the pin staying exactly where it was. Anywhere else the front of the
/// band is the pin over a program the user chose, which is the one thing the setting forbids (see
/// `give_the_band_back` and `lower_pinned_preview`).
fn where_the_band_goes_back(foreground: HWND, listing: HWND) -> HWND {
    // **A listing is not somewhere else to go.** The press recorded the frame it was made in, and
    // that recording can be missing for a click the shell was a moment behind: `0`, or a window of
    // the listing's own that is not the frame. Reading "not the listing" as "the user moved on"
    // then named the foreground — the listing itself — as the window to go behind, which lowered the
    // pin behind the very window it was picked in and cleared the front it was owed. The keyboard
    // road has no press at all and so never lowered the pin; the mouse road must land in the same
    // place, which is the front of the band, wherever the user is still in a listing or in the pin
    // (see `keep_pin_at_the_front`).
    // Asked of the place the foreground is rather than of the debt: a dialog the user is in is that place,
    // and `a_listing_is_previewed` is the answer the switch says — with `Preview Settings → General →
    // Enable in Browse Dialogs` on, a dialog is a listing and the band stays in front of it; off, it is the
    // other window the user moved to, and the band goes back as it did before a dialog was a listing.
    let nowhere_else_to_go = listing.is_invalid()
        || foreground == listing
        || foreground == pinned_window()
        || crate::app::seam::a_listing_is_previewed(foreground);

    if nowhere_else_to_go {
        HWND::default()
    } else {
        foreground
    }
}

/// Give back the topmost band a pick's press held across the listing's activation, and leave the pin where
/// the user is.
///
/// A window in the topmost band is over every program the user works in, which with `Always On Top` off is
/// the one thing a pin must never be — so the band is only ever held for the length of a pick's click, and
/// every road out of the grace that held it gives it back here rather than leaving it to whichever road
/// happens to place the window next (see `raise_pinned_preview` and `keep_pin_at_the_front`). A window that
/// is not holding the band is left alone: this is no raise, and a pin standing where the user's own clicks
/// put it is not one to move.
///
/// **The band goes back where the user is, not where the pin was raised.** `HWND_NOTOPMOST` alone puts the
/// window at the front of the ordinary band — over the program the user just moved to, which is the fault the
/// hold was a fix for, one program along. Where the window the user is in is somebody else's, the pin goes
/// below it, which is what the user's own click in that window would have done; where there is no such window
/// to go behind — the activation road, the pin itself, the desktop — the front of the band is where it belongs
/// (see `lower_pinned_preview` and `foreground_is_the_desktop`).
///
/// **A window of this app's own is no exception**, though `pid_is_the_previews` is the question the tick asks
/// about the foreground: the band is given back all the same. What that gate protects there is a pin put
/// behind its own film for as long as the film is in front, which is a band the pin places again the moment it
/// is drawn (see `band_place`) — while a band left held here is over every program the user works in until
/// something else takes it, and nothing else does.
///
/// **The band is given back whatever the settings say.** `Move To Top` is about a raise — whether a pick is
/// owed the front of the band at all — and a band already held is not that question: it is a window over every
/// program the user works in, and the setting being turned off under it is one more reason to take it away.
/// Where the pin is placed after the band goes is the setting's, since that is a raise (see
/// `lower_pinned_preview`).
///
/// `behind` is the window the pin is to go below, or no window where the front of the band is the answer. It
/// is handed in rather than read here for the same reason the grace is handed the window the user is in: a test
/// process cannot make a window of its own the foreground, and the question is only ever which window that is.
unsafe fn give_the_band_back(hwnd: HWND, behind: HWND) {
    // Said first, whatever the window's band turns out to be: a hold that is over is over, and a
    // placement after it asks the setting again (see `PIN_BAND_HELD`).
    PIN_BAND_HELD.store(false, Ordering::SeqCst);

    // **A band a press is still answering is not this road's to give back.** What is owed here is the
    // front of one press — the activation its own click ends in — and the pin following that listing owes
    // the same front for as long as that answer is owed: giving it back is the pin the popup or the
    // activation covers a tick before its own raise (see `PIN_FOLLOWING_BAND`).
    //
    // **The flag is what is asked, and not the rule it was decided by.** A band taken for a listing is
    // taken for the press that took it and given back on that press's own clock, so the question here is
    // whether the hold still stands rather than whether the user is still in a listing — asked the other
    // way, every give-back re-took the band the tick had just let go of, and the pin stayed over the
    // listing it follows with `Always On Top` off (see `settle_the_following_band`).
    if PIN_FOLLOWING_BAND.load(Ordering::SeqCst) {
        note_the_place(hwnd, "band kept: a press is still being answered for");
        unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_TOPMOST) };
        return;
    }

    if !pin_is_its_own_window() || pin_always_on_top() || !window_holds_the_topmost_band(hwnd) {
        return;
    }

    // The band goes first, whatever else this road does: the one thing it must never leave is a window in
    // the topmost band with no debt left to ask about it (see `PinFrontOwed`). It is the pair's band — the
    // host that owns the chrome gives it back and Windows takes the chrome out of it with the host (see
    // `pin_film_host::place_the_pin_in_the_band`).
    unsafe { pin_film_host::place_the_pin_in_the_band(hwnd, HWND_NOTOPMOST) };

    if behind.is_invalid() || behind == hwnd || foreground_is_the_desktop(behind) {
        return;
    }

    lower_pinned_preview(hwnd, behind);
}

/// Whether the pin stands over `window` in the z-order right now: whether walking up from that
/// window reaches the pin. The question a pick's grace is answered with, and the same one the
/// tests ask of two windows they made (see `keep_pin_at_the_front`).
///
/// It is asked rather than remembered because the answer is not this app's to keep: another window
/// being activated is that window being put in front, and where the pin stands is read off the
/// desktop rather than worked out from what this app last asked for. A pin that is put away, and one
/// whose row is off, are owed nothing and answer yes.
pub(super) unsafe fn pin_stands_over(hwnd: HWND, window: HWND) -> bool {
    if pin_is_collapsed() || !pin_update_move_to_top() {
        return true;
    }

    if window.is_invalid() || window == hwnd {
        return true;
    }

    let mut above = window;
    while !above.is_invalid() {
        if above == hwnd {
            return true;
        }

        above = GetWindow(above, GW_HWNDPREV).unwrap_or_default();
    }

    false
}

/// The front-most window a pin belongs behind: the first visible window in the z-order that is
/// neither this app's own, nor topmost, nor the desktop.
///
/// What a press in a topmost window — the taskbar, a tooltip, another app's band window — has to
/// go behind. A pin put under such a window is still over every ordinary one, and the ordinary one
/// the user is looking at is the listing it was taken behind.
pub(super) unsafe fn front_ordinary_window(except: HWND) -> HWND {
    let mut window = GetTopWindow(HWND(ptr::null_mut())).unwrap_or_default();
    let mut seen = 0;
    while !window.is_invalid() && seen < 200 {
        if window != except
            && !foreground_is_ours(window)
            && IsWindowVisible(window).as_bool()
            && !window_holds_the_topmost_band(window)
            && !foreground_is_the_desktop(window)
        {
            return window;
        }

        window = GetWindow(window, GW_HWNDNEXT).unwrap_or_default();
        seen += 1;
    }

    HWND(ptr::null_mut())
}

/// Whether the window in front belongs to this app: the pin, the menu it opens, the page the engine
/// draws, the bubble, the taskbar button that stands for the pin. A pin that owes the front owes it
/// to the listing, and the front being the app's own is the app answering itself — the press that
/// opened a menu, the click that took the pin's caption — which is not the user leaving the listing.
pub(super) unsafe fn foreground_is_ours(window: HWND) -> bool {
    let mut pid = 0u32;
    GetWindowThreadProcessId(window, Some(&mut pid));
    pid_is_the_previews(pid)
}

/// Whether `window` is a window of this app's own — one it draws in, or one of the players it began
/// for a film, whether that player is the one showing now or the one a step is replacing.
///
/// **A player's window is one of ours**, which `foreground_is_ours` alone cannot say: it knows the
/// app's own process and the player it is showing, and a step has two players alive at once (see
/// `pid_is_the_previews` and `engine_processes::holds_a_player`). It is asked where a keyboard is
/// about to be given to a window, and there the second player is exactly the wrong answer: it is
/// ended by the close that is handing the keyboard back.
pub(super) fn a_window_of_ours(window: HWND) -> bool {
    if window.is_invalid() {
        return false;
    }

    let mut pid = 0u32;
    unsafe { GetWindowThreadProcessId(window, Some(&mut pid)) };
    pid_is_the_previews(pid) || crate::app::engine_processes::holds_a_player(pid)
}

/// The window in front when the last player was begun, and when that was: where that player's own
/// window gives the foreground back to when it has taken it (see `give_the_foreground_back_from`).
///
/// **The moment is recorded with the window** because the window alone cannot say whether the ask is
/// still a launch's own: a film plays for as long as it plays, and the monitor keeps asking the
/// player's window to be styled for all of it — a front *that* window took an hour after the launch is
/// not the activation this record is for, and handing it back is the app undoing whatever the user has
/// done since (see `a_front_request_is_young_enough`).
static FOREGROUND_BEFORE_A_PLAYER: Mutex<Option<(isize, Instant)>> = Mutex::new(None);

/// Remember the window in front before a player is begun, because a window this app begins is never
/// the window the user is in.
///
/// The player's window is created *activated* — `WS_EX_NOACTIVATE` is put on it afterwards, by the
/// monitor's first pass (see `apply_noactivate_to_hwnd`) — so the launch takes the keyboard from
/// whatever had it and nothing gives it back. Read here rather than at the give-back, because by
/// then the window that had it is behind the player's own.
///
/// **The window it recorded is written out**, because that window is what decides whose front the
/// hand-back is: a window of this app's is the pin's, and a window of somebody else's is theirs (see
/// `a_hand_back_goes_to`). A run that reads `foreground given back …` without the line before it
/// cannot say whether the front came off the pin or off the listing.
pub(super) fn note_the_foreground_before_a_player() {
    let front = unsafe { GetForegroundWindow() };
    if let Ok(mut before) = FOREGROUND_BEFORE_A_PLAYER.lock() {
        *before = Some((front.0 as isize, Instant::now()));
    }
    note_pin_trace!(
        "foreground before a player {:?} ours {}",
        front,
        a_window_of_ours(front) as u8,
    );
}

/// Where the foreground goes when a player this app began has taken it: nowhere where it has not,
/// and otherwise the window the keyboard belongs to (see `a_foreground_to_give_back`).
///
/// A player's window holding the foreground is not a cosmetic fault. It is the window a low-level
/// keyboard hook compares against the two handles the pin publishes
/// (`key_input::pin_owns_caret`), so for as long as it holds it a standing pin answers **every**
/// `Space` on the machine — the one pressed in the listing to pin a file, the one typed at a name —
/// and a pin that is not Always On Top claims a keyboard nobody offered it.
pub(super) fn a_players_foreground_goes_to(
    front: HWND,
    player: HWND,
    before: (isize, Instant),
) -> Option<HWND> {
    if player.is_invalid() || front != player {
        return None;
    }

    let behind = a_foreground_to_give_back(before.0, player.0 as isize);
    let behind = HWND(behind as *mut _);
    (!behind.is_invalid() && behind != player).then_some(behind)
}

/// Whether a hand-back is still the launch's to make, **for the band the player belongs to**.
///
/// **The bound is the pin's, and a hover keeps the road it has always had.** A pin is the window the
/// user is working in, so a front asked for it long after the launch that would have put it there is
/// the ask undoing a click the user has made since (see `a_front_request_is_young_enough`). A hover is
/// not: it is put up under the pointer and taken down by it, nothing of the user's is in front of it,
/// and the front its player takes is given back however long the player took to appear — which is what
/// this road did before the pin's own staleness was asked about here.
pub(super) fn the_hand_back_is_still_wanted(
    pinned: bool,
    before: (isize, Instant),
    now: Instant,
) -> bool {
    !pinned || a_front_request_is_young_enough(before.1, now)
}

/// The window the last player was begun in front of, and when — or nothing where no player has been
/// begun yet (see `FOREGROUND_BEFORE_A_PLAYER`).
fn the_foreground_before_a_player() -> Option<(isize, Instant)> {
    FOREGROUND_BEFORE_A_PLAYER
        .lock()
        .ok()
        .and_then(|before| *before)
}

/// The window a player's window gives the foreground back to: the window the launch found in front,
/// where that one is still there and is not itself a player, and the ordinary window behind the
/// player where it has gone.
///
/// **A window of this app's own is allowed here, and it is the whole point of recording the window
/// before the launch.** A step begins a player while the user is in the pin, and the window that had
/// the keyboard a moment before the player was begun is the pin's own: giving it back there is what
/// keeps an arrow walking the pin's folder after a step, where looking through it to the listing
/// would take the pin's keyboard away each time it stepped. What is not allowed is a *player* — the
/// outgoing film's window, which the launch found in front because it had taken the foreground
/// itself, and which a hand-over may be about to end.
///
/// The ordinary window behind is what a launch with nothing recorded — or with a player recorded —
/// leaves the keyboard with: the listing the user was working in, which is the window their own next
/// click would have made the foreground anyway (see `the_window_behind`).
fn a_foreground_to_give_back(recorded: isize, player: isize) -> isize {
    let recorded = HWND(recorded as *mut _);
    let a_player = |window: HWND| {
        let mut pid = 0u32;
        unsafe { GetWindowThreadProcessId(window, Some(&mut pid)) };
        crate::app::engine_processes::holds_a_player(pid)
    };

    if !recorded.is_invalid() && unsafe { IsWindow(recorded).as_bool() } && !a_player(recorded) {
        return recorded.0 as isize;
    }

    unsafe { front_ordinary_window(HWND(player as *mut _)) }.0 as isize
}

/// Give the foreground back where a window this app began has taken it (see
/// `a_players_foreground_goes_to`).
///
/// **The ask is kept, and a refusal is asked again rather than left standing.** The window the front
/// was taken from is a window of somebody else's (the listing, a browser) and this process is not in
/// front, so the first `SetForegroundWindow` is often refused outright — and what a refusal leaves is
/// the front on the player's window, a window this app has just made invisible, so no visible window
/// is active at all: Explorer paints no caption and no hover, Chrome stops painting its UI, until the
/// user clicks something. A second ask with the window the front was recorded from is the one Windows
/// honours here, because it is the window the user's own last click made active (see
/// `a_hand_back_goes_to`).
///
/// Safety: `player` is a window this app began, and the window handed the foreground is read from
/// the desktop rather than held by the caller.
pub(super) unsafe fn give_the_foreground_back_from(player: HWND) {
    let front = GetForegroundWindow();

    // **A request that has run out is a request nothing is coming for**, and the front it would give
    // back is one the user has made since: a player's window is styled for as long as its film plays,
    // so this road runs long after the launch that armed it, and the window that activation took the
    // front from is not the window that is in front now (see `a_players_foreground_goes_to`).
    let Some(before) = the_foreground_before_a_player() else {
        return;
    };
    if front == player && !the_hand_back_is_still_wanted(pinned(), before, Instant::now()) {
        note_pin_trace!(
            "foreground left where it is: the launch that asked for it is {}ms old",
            before.1.elapsed().as_millis(),
        );
        return;
    }

    if let Some(taken_from) = a_players_foreground_goes_to(front, player, before) {
        let owed = a_hand_back_goes_to(taken_from, a_pin_that_stands());
        let mut behind = owed;
        let mut granted = unsafe { SetForegroundWindow(behind) }.as_bool();
        if !granted && owed != taken_from {
            // **A front this app may not take for the pin is still owed to the window it came from.**
            // Never left on a window the app has just made invisible: a window nobody can see is a
            // window nobody has (see the note over this function).
            behind = taken_from;
            granted = unsafe { SetForegroundWindow(taken_from) }.as_bool();
        }
        // The one line a run needs to say which window a player had taken the foreground from, where
        // it went and whether it went: written only where one really was taken, so a run that reads
        // the trace for the `Space` that toggled a pin out of the listing has the window that let it
        // happen.
        let after = unsafe { GetForegroundWindow() };
        note_pin_trace!(
            "foreground given back {:?} -> {:?} granted={} front_before={:?} front_after={:?}",
            player,
            behind,
            granted as u8,
            front,
            after,
        );
    }
}

/// The pin's own window, where a pin stands in one — the window a step's hand-back goes to.
///
/// A pin drawn in the preview window, a hover and an audio pin stand in no window of their own, and
/// there is nothing to prefer (see `pin_real_window::real_pin_window`). **A pin collapsed into a
/// bubble is no window of the user's either**: the bubble is a stand-in on the desktop, and a front
/// handed to the window standing behind it is a front handed to a window nobody is looking at.
pub(super) fn a_pin_that_stands() -> Option<HWND> {
    (pinned() && !pin_is_collapsed())
        .then(pin_real_window::real_pin_window)
        .flatten()
}

/// The window a player's hand-back goes to, **by the window the front was taken from**.
///
/// **A window of this app's keeps the front it had.** A step is made in the pin, the pin is the window
/// the keyboard belongs to, and the launch that steps it records the pin as the window the front came
/// from — so the hand-back goes there rather than to the player's own window, and an arrow walking the
/// pin's folder keeps working.
///
/// **A window of somebody else's gets its own front back.** A click in the listing is made in the
/// listing, and the player a click begins takes the front off it. Handing that front to the pin is how
/// the front was left on a window this app had just made invisible, bottom of the z-order and
/// unclickable, with the topmost pin over it — no visible window active, no `WM_ACTIVATE` for Explorer
/// or Chrome, and a browser that does not paint its UI until it is clicked again (see
/// `give_the_foreground_back_from`).
pub(super) fn a_hand_back_goes_to(taken_from: HWND, the_pin: Option<HWND>) -> HWND {
    if !taken_from.is_invalid() && !a_window_of_ours(taken_from) {
        return taken_from;
    }

    the_pin.unwrap_or(taken_from)
}

/// The window a keyboard belongs to where one of this app's own has it: the window that had the
/// keyboard before it — `recorded` — and, where that one has gone or is one of ours, the ordinary
/// window behind `ours`.
///
/// **A keyboard handed to a window that cannot take it is a keyboard nobody has.** The pin records
/// where its keyboard came from when it takes it (`PinKeyboard { behind }`) and hands it back when
/// it ends, and a step begins a player between the two: recorded as the window behind, the
/// hand-back asks for a window the pin is about to kill, `SetForegroundWindow` is refused, and the
/// foreground stays on a window of this app's — which publishes no pin, answers no pointer and
/// hovers nothing until the user clicks the listing to make it the foreground again. Which is the
/// whole of what "nothing at all, until I click Explorer" was.
pub(super) fn the_window_behind(recorded: isize, ours: isize) -> isize {
    let recorded = HWND(recorded as *mut _);
    if !recorded.is_invalid()
        && recorded.0 as isize != ours
        && !a_window_of_ours(recorded)
        && unsafe { IsWindow(recorded).as_bool() }
    {
        return recorded.0 as isize;
    }

    let behind = unsafe { front_ordinary_window(HWND(ours as *mut _)) };
    if behind.is_invalid() {
        0
    } else {
        behind.0 as isize
    }
}

/// Whether a process is this app or the player it runs the film with.
///
/// **A player's window is the preview's, though its process is not.** The film is drawn by ffplay or
/// mpv — a window of somebody else's standing in the pin's media band — and what it is not is a
/// program the user is working in. Read as one, the window is a foreground the pin owes nothing to:
/// the tick put the pin behind its own film the moment that window came up in front, which is the
/// pin going out of the band with the picture left over it, and a press that picked a file went the
/// same way whenever the new film's window came up before the raise could land (see
/// `foreground_is_ours`, which is the two questions this answers for the watch and for the window a
/// demotion goes behind).
pub(super) fn pid_is_the_previews(pid: u32) -> bool {
    pid != 0 && (pid == unsafe { GetCurrentProcessId() } || pid == VIDEO_PID.load(Ordering::SeqCst))
}

/// Whether the window in front is the desktop rather than a program: the shell's `Progman`, which is
/// what a press on the wallpaper leaves in front, or the `WorkerW` an animated wallpaper is drawn
/// in. The desktop's icons are a listing this app previews (see `explorer_hook::desktop`), so this is
/// still not a window to lower a pin *behind*: the desktop is the bottom of the z-order.
///
/// A press on the desktop names no file, so the pin gives the front back (see
/// `lower_pinned_preview`) — but not by going *below* the desktop: the desktop is the bottom of the
/// desktop's own list, and a pin put under it is a pin behind the wallpaper. The band is given back
/// and the place the pin stands in kept, which is what an ordinary window no other window was
/// pressed over keeps.
pub(super) unsafe fn foreground_is_the_desktop(window: HWND) -> bool {
    let mut name = [0u16; 32];
    let len = GetClassNameW(window, &mut name).max(0) as usize;
    let class = String::from_utf16_lossy(&name[..len.min(name.len())]);
    class == "Progman" || class == "WorkerW"
}

/// Put the thing a pin leaves a band open for where that band is: the player's own window, or
/// the browser's, each of which is a window standing in the hole the pinned window leaves — so
/// that the picture is theirs and the caption is this app's (see `render_pinned_preview_at`).
///
/// It is asked where a box changes — a pin taken up, a window maximized, restored, dragged or
/// resized — and not once a tick: the tick has its own, slower re-assertion for the player's
/// window, and a browser that is told the same bounds it already has every sixteen milliseconds
/// is work nobody asked for.
/// The box a pinned document's viewer is given: the pin's content band less the margin of the
/// pin's own pixels kept around it (see `PIN_DOCUMENT_MARGIN_PIXELS`).
///
/// The margin is the whole of what keeps the pin a pin around a document: the viewer covers neither
/// the window's edges, so a press on one is still a press on an edge, nor the caption above it. The
/// band it is taken out of is the media's own box, so what the pin paints is the band and the
/// margin is what is seen of it (see `render_pinned_preview_at`).
pub(super) fn the_documents_area(
    content: ScreenRegion,
    dpi: u32,
) -> crate::engines::webview_preview::Area {
    let margin = logical_px(dpi, PIN_DOCUMENT_MARGIN_PIXELS).max(1);

    crate::engines::webview_preview::Area {
        x: content.0 + margin,
        y: content.1 + margin,
        width: (content.2 - content.0 - 2 * margin).max(1),
        height: (content.3 - content.1 - 2 * margin).max(1),
    }
}

/// Whether the pin's band is a PDF's, which is placed by the same road a page is: the viewer is a
/// window of its own standing in the band, and every road that raises, shows or re-boxes the pin has
/// to put it there (see `place_pinned_siblings` and `engines::pdf_viewer`).
///
/// **And whether the pin hands a document to a browser at all**, which is the pin's own mode —
/// `Document → Pin Mode → Full Mode` at its take-up, turned over per pin since (see
/// `the_pinned_document_is_full`). Off for this pin, this answers no on every road it is asked — no viewer is asked for, and
/// the one a pin is holding is let go of by the next placement — so a pinned document is the single
/// page a hover of the same file is, drawn in the band by this app.
pub(super) fn the_bands_pdf_viewer_is_owed() -> bool {
    pinned_content().is_some()
        && the_pinned_document_is_full()
        && CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| media.as_ref().map(|media| media.media_type))
            == Some(MediaType::Pdf)
}

/// Whether the pin's band is a PDF's at all — the file rather than the row, which is what a placement
/// asks when it is deciding whether a viewer standing in the band is one to let go of (see
/// `the_bands_pdf_viewer_is_owed`).
fn the_band_is_a_pdfs() -> bool {
    pinned_content().is_some()
        && CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| media.as_ref().map(|media| media.media_type))
            == Some(MediaType::Pdf)
}

/// **A pinned PDF is worked in rather than looked at**, so its band is handed to Chromium's own
/// viewer at the take-up and every box change after it: what stands on screen until the document
/// arrives — and for good where it never does — is the static raster the pin already holds (see
/// `engines::pdf_viewer`).
pub(super) fn open_the_pins_pdf_viewer(
    kind: Option<MediaType>,
    path: &Path,
    content: ScreenRegion,
    dpi: u32,
) {
    if kind != Some(MediaType::Pdf) {
        return;
    }

    let window = pinned_window();

    if window.is_invalid() {
        return;
    }

    crate::engines::pdf_viewer::open(
        path,
        window.0 as isize,
        the_documents_area(content, dpi),
        the_pinned_document_is_full(),
    );
}

/// Whether the pair — the pin's band and the document that belongs in it — has come apart, which is a
/// placement owed rather than one already made: the question the preview loop's tick asks (see
/// `engines::pdf_viewer::a_placement_is_owed`).
///
/// **The two moves are separate windows of two threads, and this is what tests that they agree.** A
/// road that re-boxes a pin moves the pin's own window in one call and publishes the box for the
/// document in another — a centring, a maximize, a restore, a step of a walk, a display change, a
/// swap — and the second of them is a round trip into a thread that may be mid-navigation. What a
/// lost placement leaves is a document standing beside the pin it belongs to, with nothing of the
/// pin's left to ask again until a box change the hand has to cause.
///
/// **It is also the pin's own mode, both ways.** A pin whose own mode says the page — its own menu
/// switched it, or its take-up began as the page — is owed the placement that lets go of a viewer,
/// and one whose own mode says whole is owed the placement that asks for one: nothing of the pin's
/// own is re-boxed for either. The setting itself is answered at a take-up and never under a pin that
/// stands.
///
/// Asked of the band the pin has now, the box the document was last put at and the row, and of nothing
/// else: a tick where they agree pays a handful of reads, and one where they do not is the tick that
/// repairs the pair.
pub(super) fn the_pins_document_is_not_where_it_belongs() -> bool {
    // The file first, because it is the one question that costs a single read for every pin of every
    // other kind: a pin whose media is not a page has no document on any road and asks nothing.
    let kind = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type));

    if kind != Some(MediaType::Pdf) {
        return false;
    }

    let Some(content) = pinned_content() else {
        return false;
    };

    let owner = pinned_window();

    if owner.is_invalid() {
        return false;
    }

    let area = the_documents_area(content, dpi_at(content.0, content.1));

    crate::engines::pdf_viewer::a_placement_is_owed(
        owner.0 as isize,
        area,
        the_pinned_document_is_full(),
    )
}

pub(super) fn place_pinned_siblings() {
    let Some(content) = pinned_content() else {
        return;
    };

    // **A pinned PDF's band is Chromium's, and this is the one road that knows both the window the
    // pin stands in and the box it stands in**: a take-up, a swap, a walk, a maximize, a display
    // change all arrive here, and the module answers one ask per file (see `open_the_pins_pdf_viewer`).
    // The box is the band *less* the margin the pin keeps around the document, and it is asked for
    // on every one of those roads rather than once: a viewer at a stale box is a viewer over the
    // pin's own frame (see `the_documents_area`).
    let document_dpi = dpi_at(content.0, content.1);

    // A viewer owed, up or arriving for this pin while its band is not a document's is a stray:
    // the swap that moved the band off the document let go of it (see `take_down_pinned_media`),
    // and this is the net under that road for the roads that reach here without it — a pin
    // brought back from its bubble on another file, say. Asked before the branches so the close
    // below is one road whichever of the two answers brought us here.
    let pin_window = pinned_window();
    let stray_viewer = !pin_window.is_invalid()
        && crate::engines::pdf_viewer::a_placement_is_owed(
            pin_window.0 as isize,
            the_documents_area(content, document_dpi),
            false,
        );

    if the_bands_pdf_viewer_is_owed() {
        if let Some((path, _)) = pinned_media_owner() {
            open_the_pins_pdf_viewer(Some(MediaType::Pdf), &path, content, document_dpi);
        }
    } else if the_band_is_a_pdfs() || stray_viewer {
        // **A band that has gone back to being a page rather than a document holds no viewer**, which
        // is the pin's own mode saying the page — its menu turned it back, or its take-up began as the
        // page: the window, the controller and the browser behind it are this road's to let go of, and
        // the band is the single page this app draws from here rather than a document nothing asks about
        // (see `engines::pdf_viewer::close_the_pin`). The paint that replaces it is owed on the change
        // the viewer thread publishes as it closes.
        //
        // The stray half is the same close for a band that has moved on to another kind — a film or
        // a picture picked in the listing while a document's viewer stood in the band: the swap's
        // take-down is what lets go of it, and this net catches the roads that reach a placement
        // without one, so no viewer is ever left standing over a file that is not a document.
        let pin = pinned_window();

        if !pin.is_invalid() {
            crate::engines::pdf_viewer::close_the_pin(pin.0 as isize);
        }
    }

    // The pin's own window is the key: a viewer is placed for the pin that owns it, and a box of
    // one pin is no box of another (see `engines::pdf_viewer::Place`).
    let owner = pinned_window();
    if !owner.is_invalid() {
        crate::engines::pdf_viewer::place(
            owner.0 as isize,
            the_documents_area(content, document_dpi),
        );
    }

    let kind = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type));
    // Read once, so that the window the ask moves and the rectangle the registration is pointed at are
    // the same band of the same pin (see `engine_page_in_the_band`).
    let page = engine_page_in_the_band();

    match kind {
        // **A model is the same kind of thing as a film here** — a picture in a window of the host's,
        // which is the box the Shell stretches f3d's own window into — so its band is owed the same
        // placement, and a hand carrying or pulling the pin leaves the picture behind without it (see
        // `f3d_player`).
        Some(MediaType::Video) | Some(MediaType::Model) => ensure_pinned_sibling_box(content),
        // A document is the same kind of thing — a window of somebody else's standing in the pin's
        // band — and it is put back where it stands rather than asked for again: a page this
        // engine holds is a window that moves with the box rather than a document to navigate to
        // (see `webview_preview::raise`). The ask matters as much as the box does, because the pin
        // may have just been raised over the window that was covering the page as well, and a page
        // left behind would be a caption standing over the listing it was following.
        //
        // Where the ask puts the page is `Host::put_window`'s answer and not the band's alone: a page
        // that runs is put in front of the pin, and a page the pin draws is a source at the bottom of the
        // order that the pin shows through the Shell's thumbnail of it (see `pin_page_thumbnail`).
        Some(MediaType::EngineSvg) | Some(MediaType::EngineFont) => {
            if let Some((path, content)) = page.as_ref() {
                webview_preview::raise(
                    path,
                    webview_preview::Area {
                        x: content.0,
                        y: content.1,
                        width: (content.2 - content.0).max(1),
                        height: (content.3 - content.1).max(1),
                    },
                    engine_background(path),
                );
            }
        }
        _ => {}
    }

    // **The Shell's thumbnail of the page is re-pointed with the band, and it is a rectangle's work.** The
    // page's own window is placed by the ask above and not here, and what the pin draws of it is the
    // registration — so this is the call a band change of any kind (a drag, a resize, a display move) is
    // owed, and the one a step of a drag costs nothing of, the band being the same rectangle in the pin's
    // client wherever the pin stands (see `pin_page_thumbnail`).
    pin_page_thumbnail::the_page_was_placed(page.map(|(_, content)| content));
}

/// The engine-drawn page a pin of its own is framing, and the band it stands in: what every road
/// that raises the pin asks before it decides what the band owes.
///
/// Some only for a pin that is up, not collapsed, standing in its own window and showing an
/// engine-drawn page (an SVG, a font specimen, or the HTML page the engine is handed as
/// `EngineSvg`, see `engine_svg_media`). Every other kind has nothing of the browser's in its band.
///
/// **Which of the two roads the page is on is `a_running_page_holds_the_band`'s answer**, not this one's:
/// a page that runs is a window of the desktop's in front of the pin, and every other page is a source the
/// pin draws through the Shell's thumbnail and never raises (see `pin_page_thumbnail`).
pub(super) fn engine_page_in_the_band() -> Option<(PathBuf, ScreenRegion)> {
    if !pin_is_its_own_window() {
        return None;
    }
    let kind = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.media_type));
    if !matches!(
        kind,
        Some(MediaType::EngineSvg) | Some(MediaType::EngineFont)
    ) {
        return None;
    }
    let content = pinned_content()?;
    let (path, _) = pinned_media_owner()?;
    Some((path, content))
}

/// Whether the page in the pin's band stands **in front of** the pin: a page that runs is the user's to
/// click, so its window keeps the band above the pin's and a press on the band never reaches the pin at
/// all — the one thing a pin of a page owes the band dance every other pin does not (see
/// `put_pin_at_the_front`).
///
/// Every other page is the pin's *picture*: a source at the bottom of the order, invisible and
/// click-through, drawn into the pin by the Shell's thumbnail of it (see `pin_page_thumbnail`), so a press
/// on it is the pin's own and the pin is raised by the click that landed on it like any other kind.
pub(super) fn a_running_page_holds_the_band() -> bool {
    engine_page_in_the_band().is_some() && webview_preview::the_shown_page_runs()
}

/// Whether the page a pin is standing on is on the screen, which is what a pin of an engine kind waits for
/// before anything of it is raised.
///
/// A page a pin is standing on is a window the browser draws, and the engine names its file only once the
/// page is on the screen (`webview_preview::showing_path`), which is the same gate the hover road puts a
/// document's window up by. A pin put up on a source that has presented nothing is a band the Shell fills
/// with its own picture of that source — a window's icon, which is the system's default application
/// pictogram for the engine's class — so the window is owed the page rather than the wait (see
/// `show_pinned_window`).
///
/// Every other answer is yes: no pin at all, a pin of a kind the engine does not draw, and a pin whose file
/// the engine has already published.
pub(super) fn the_pins_page_is_on_the_screen() -> bool {
    if !pinned() || !current_media_type().is_some_and(|kind| kind.is_engine()) {
        return true;
    }

    webview_preview::is_showing() && webview_preview::showing_path() == pinned_path()
}

/// The media box of the pin that is up, or nothing when there is no pin or it is collapsed: a
/// collapsed pin has no bands for anybody else's window to stand in.
pub(super) fn pinned_content() -> Option<ScreenRegion> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    (!pin.collapsed).then_some(pin.content)
}

/// The card's own controls as they stand, read in one look and handed over rather than asked for
/// under the media's own lock — see `MediaData::refresh_audio_card`.
///
/// It is a function rather than a read of the pin inside that paint because both the paint and the
/// relayout are reached with `CURRENT_MEDIA` already held, and a pin's lock asked from under it is
/// a lock this thread may already own: `toggle_pinned_playback` reaches `CURRENT_MEDIA.lock()`
/// from paths that have been near the pin's, so the two are taken in this order everywhere and
/// never the other way round.
///
/// `paused` is the loop's own record of where a player of this app's is being held, and is the
/// only half of the play button's answer this side writes down: whether the engine is holding the
/// sound is the engine's own, and is asked here (see `a_sound_that_is_held`).
pub(super) fn pinned_audio_chrome(paused: Option<f64>) -> Option<CardChrome> {
    // The published flag rather than the state: this is asked on every tick that does a full
    // media look, and a run with nothing pinned pays one atomic read for it.
    if !pinned() {
        return None;
    }

    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    // A collapsed pin has no card on screen, and a card with no window to press is a card with no
    // controls — the same answer `audio_preview::Card::controls` gives a hover.
    if pin.collapsed {
        return None;
    }

    // Whether a player is running behind the card, which is what the play button's glyph says:
    // the engine's own answer where the engine is the one holding the sound, and the hold a key
    // wrote down for a player of this app's, which was ended to hold it (see
    // `a_sound_that_is_held`). It is asked behind the kind the pin is showing, because this is
    // asked on every tick with a pin of any kind up and a card that is not on screen has no
    // button to draw one either.
    let playing = if pin_shows_an_audio_card(pin) {
        let player = audio_track::playable(&pin.path)
            .map_or(Player::Ffmpeg, |track| playing_player(&pin.path, &track));

        !a_sound_that_is_held(paused, player, video_player::is_paused())
    } else {
        true
    };

    Some(CardChrome {
        playing,
        volume: pin.volume.level,
        always_on_top: pin_always_on_top(),
        // The card drawn in this process's window says what became of the window: a pin, or one
        // that was handed to a process of its own and drew its own card from then on (see
        // `app::detach`).
        detached: crate::app::detach::is_detached(),
        hovered: pin.audio_hovered,
        pressed: pin.audio_pressed,
        window_buttons: pin.audio_window_buttons,
    })
}

/// Whether this pin is showing a sound's card, which is the one kind whose card carries its own
/// controls — and the answer every question about one of them is gated on.
///
/// It is asked of the pin's own three facts rather than of the media's kind, and that is the whole
/// of why it is a function at all: a window procedure that had to take the media's lock to know
/// what it was showing would be one that could be asked while that lock is held (see
/// `MediaData::refresh_audio_card`), and the three facts are all settled at the take-up from the
/// kind anyway. A sound is the only kind with no transport strip, no overlay chrome and no frame
/// of its own to be resized within.
pub(super) fn pin_shows_an_audio_card(pin: &PinnedPreview) -> bool {
    !pin.collapsed && !pin.transport_bar && !pin.overlay && pin.frame == PinFrame::None
}

/// The box a pin of a sound is given, which is the box its hover was:
/// the box of the card as it is drawn, at the share its frame was
/// painted at, so a change to Audio Scaling that arrived while the
/// hover was up does not resize the window pinning it.
///
/// A pin's card carries its controls where a hover's does not, but it is not a different card:
/// the buttons stand in the bar's own row and are carved out of the bar's width, so the card a pin
/// measures is the card a hover measured — at the audio room, the same room the hover's own
/// card is measured at (see `audio_box_room`) — and the window is the one the hover put up (see
/// `audio_preview::bar_row`). The card is measured again all the same, with the controls it is
/// going to carry on it and a clock at nothing — which button is lit is not part of the layout —
/// and the hover's own top left corner is kept: where a window is put is the hover's place, and
/// the clamp the take-up runs afterwards pulls a box the card would not fit back onto the display
/// (see `pinned_caption_height` for the kind that has no caption above this one at all).
pub(super) fn pinned_audio_card_box(
    rect: ScreenRegion,
    path: &Path,
    dpi: u32,
    scale: PreviewScale,
) -> ScreenRegion {
    let chrome = Some(CardChrome {
        playing: false,
        volume: current_audio_volume(),
        always_on_top: pin_always_on_top(),
        // A box measured for a pin that is about to stand: no mark's ink is part of a card's layout,
        // so what the detach button would say is not asked here.
        detached: false,
        hovered: None,
        pressed: None,
        window_buttons: false,
    });
    let Some(card) = audio_card(path, None, None, 0, 0, chrome) else {
        return rect;
    };

    let room = audio_box_room(work_area_at(rect.0, rect.1), scale, dpi);
    let Some((width, height)) = audio_preview::measure(
        &card,
        room.width.max(1),
        room.height.max(1),
        dpi,
        audio_options_of(scale),
    ) else {
        return rect;
    };

    (
        rect.0,
        rect.1,
        rect.0 + width as i32,
        rect.1 + height as i32,
    )
}

/// The options a pinned sound's card is drawn with: the ones its card
/// was taken up with — the options the share it remembers names — kept
/// beside the dpi and the box it was taken up at (see
/// `PinnedPreview::audio_scale`), so the card's own arithmetic — the press,
/// the seek, the volume popup's geometry, the window buttons' band — is
/// answered against the layout the card is drawn in rather than the
/// configuration's, and a change to Audio Scaling reaches the next take-up.
/// A pin that remembers none — one that shows no sound's card — is answered
/// with the configuration's.
pub(super) fn pinned_audio_options(pin: &PinnedPreview) -> AudioPreviewOptions {
    pin.audio_scale
        .map(audio_options_of)
        .unwrap_or_else(current_audio_options)
}

/// The card's own control the pointer is over, asked of the card's own layout and answered in the
/// window's own coordinates: the card fills the pin's media box and is drawn at the media band's
/// own row, so the point is taken to the card the way a press on it is (see `media_point` and
/// `pinned_band_rows`).
pub(super) fn pin_audio_control_at(pin: &PinnedPreview, x: i32, y: i32) -> Option<CardControl> {
    if !pin_shows_an_audio_card(pin) {
        return None;
    }

    let (top, _) = pinned_media_band_rows(pin);

    audio_preview::control_at(
        x,
        y - top,
        (pin.content.2 - pin.content.0).max(1) as u32,
        pin.dpi,
        pinned_audio_options(pin),
        true,
    )
}

/// Every one of those controls' boxes in screen coordinates, taken to the card the way
/// `pin_audio_control_at` takes a point: the card fills the pin's media box and is drawn at the media
/// band's own row, so only y is offset, and the pin's window box places the card on the screen.
///
/// The window procedure answers a press on the card out of these boxes and so does the hook, which is
/// the whole point of publishing them: a control laid out for a paint and hit-tested by another
/// arithmetic answers a press in the middle of the facts line (see `audio_preview::control_hit_boxes`).
pub(super) fn pin_audio_control_rects(
    pin: &PinnedPreview,
) -> [Option<ScreenRegion>; audio_preview::CARD_CONTROL_BOXES] {
    let mut boxes = [None; audio_preview::CARD_CONTROL_BOXES];
    if !pin_shows_an_audio_card(pin) {
        return boxes;
    }

    let (band_top, _) = pinned_media_band_rows(pin);
    let (window_left, window_top, _, _) = pin.window_box();
    let width = (pin.content.2 - pin.content.0).max(1) as u32;

    for (slot, control) in boxes.iter_mut().zip(audio_preview::control_hit_boxes(
        width,
        pin.dpi,
        pinned_audio_options(pin),
    )) {
        *slot = control.map(|rect| {
            (
                window_left + rect.left,
                window_top + band_top + rect.top,
                window_left + rect.right,
                window_top + band_top + rect.bottom,
            )
        });
    }

    boxes
}

/// Whether the pointer is on the facts line of the card a pin is showing, which is the whole of what
/// engages that line's scroll (see `NameScroll::set_engaged`).
///
/// The row is stored in the card's own pixels, taken at the take-up where the card's clock is (see
/// `note_audio_facts_rect`), so the point is taken to the card the way a press on it is: the media
/// band's own top row is the one thing between the window and the card (see `pin_audio_control_at`).
/// Nothing for a pin showing no sound's card — and no line, and no box.
pub(super) fn pin_audio_facts_at(pin: &PinnedPreview, x: i32, y: i32) -> bool {
    let Some((left, top, right, bottom)) = pin.audio_facts_rect else {
        return false;
    };

    let (band_top, _) = pinned_media_band_rows(pin);
    let y = y - band_top;

    x >= left && x < right && y >= top && y < bottom
}

/// Write down the row of the facts line the card a pin is showing is drawn in, asked of the card's own
/// arithmetic at the one moment its clock is in hand — the take-up every install ends on, and the
/// take-up a pin comes up at (see `event_loop`'s own `PreviewMessage::Pin` arm).
pub(super) fn note_audio_facts_rect(
    path: &Path,
    elapsed: Option<f64>,
    duration: Option<f64>,
    width: u32,
    dpi: u32,
) {
    let row = audio_facts_rect(path, elapsed, duration, width, dpi)
        .map(|rect| (rect.left, rect.top, rect.right, rect.bottom));

    if let Some(mut state) = pin_state() {
        if let Some(pin) = state.pin_mut() {
            pin.audio_facts_rect = row;
        }
    }
}

/// Whether the facts line of the card on screen is to travel: a pin answers with the pointer resting
/// on its line, which is asked on the move and on the tick (see `pin_audio_facts_at`), and a card with
/// no pin behind it is a hover's, whose line travels as it always has — nobody's pointer is on a
/// window nobody is in.
pub(super) fn audio_facts_line_engaged() -> bool {
    if !pinned() {
        return true;
    }

    pin_state()
        .and_then(|state| state.pin().map(|pin| pin.audio_facts_hovered))
        .unwrap_or(true)
}

/// Whether the card's two window buttons are showing at the window's own point: the top band as
/// tall as the buttons' own hit boxes (see `audio_preview::window_button_band`) *and* the columns
/// from the leftmost button to the rightmost widened by a hand's margin (see
/// `audio_preview::window_button_span`). Both axes are needed: the band alone spans the window's
/// whole width, so a hand in the card's top-left would ask for buttons standing at its top-right.
///
/// The x is the window's own, which is the card's own: the card fills the pin's media box and is
/// drawn at the media band's row, so only y is offset (see `pin_audio_control_at`).
pub(super) fn pin_audio_window_buttons_at(pin: &PinnedPreview, x: i32, y: i32) -> bool {
    if y >= audio_preview::window_button_band(pin.dpi, pinned_audio_options(pin)) {
        return false;
    }

    let width = (pin.content.2 - pin.content.0).max(1);
    let (left, right) =
        audio_preview::window_button_span(pin.dpi, pinned_audio_options(pin), width);

    x >= left && x < right
}

/// How far above and below the card's command bar a hand still asks it out, in logical pixels:
/// the row's own rows are tight around a three-pixel track, and a hand aiming at the buttons
/// stands a little outside them.
pub(super) const AUDIO_COMMAND_BAR_REVEAL_PIXELS: f32 = 16.0;

/// The rows of a pinned sound's card the pointer asks its command bar out from, in the window's
/// own coordinates, or nothing where the pin is showing no card of a sound's.
///
/// The band is the row the card's own controls are drawn in — the bar's line together with the
/// buttons standing on it, which reach above and below that line — widened by
/// `AUDIO_COMMAND_BAR_REVEAL_PIXELS` on each side at the display's scale. A hand on the artwork's
/// own rows is a hand on the picture and not on the bar, and a bar that came out for it would be a
/// row of controls over the very thing the window is for (see `pin_audio_control_revealed`).
pub(super) fn pin_audio_command_bar_band(pin: &PinnedPreview) -> Option<(i32, i32)> {
    let width = (pin.content.2 - pin.content.0).max(1) as u32;
    let options = pinned_audio_options(pin);
    let bar = audio_preview::control_box(CardControl::Seek, width, pin.dpi, options, true)?;
    let button = audio_preview::control_box(CardControl::Previous, width, pin.dpi, options, true)?;

    let (top, _) = pinned_media_band_rows(pin);
    let margin = logical_px(pin.dpi, AUDIO_COMMAND_BAR_REVEAL_PIXELS);

    Some((
        top + bar.top.min(button.top) - margin,
        top + bar.bottom.max(button.bottom) + margin,
    ))
}

/// Whether a pointer at `y`, the window's own row, is near enough the card's command bar to light
/// `control`: the row's controls only inside the bar's band, and the two window buttons wherever
/// they are answered — they stand in a band of their own at the top of the card (see
/// `pin_audio_command_bar_band` and `pin_audio_window_buttons_at`).
pub(super) fn pin_audio_control_revealed(
    pin: &PinnedPreview,
    y: i32,
    control: CardControl,
) -> bool {
    if matches!(
        control,
        CardControl::AlwaysOnTop | CardControl::Detach | CardControl::Minimize | CardControl::Close
    ) {
        return true;
    }

    pin_audio_command_bar_band(pin).is_some_and(|(top, bottom)| y >= top && y < bottom)
}

/// Put a window of somebody else's — the player's — where a pinned window's media band is.
///
/// **A film mpv draws travels with the band without ever changing the order.** Its window is
/// topmost by itself (`--ontop`), and the pin stands over it; moving both with the order left
/// alone keeps it that way — a raise of the film first puts it over the pin's own chrome for a
/// frame, which is the blink, and a raise of the pin after it is a second reorder per pointer
/// move, which is the drag's slowness. So the film is moved without a raise and the pin is not
/// re-raised here at all (see `player_order`, whose hold-offs stand for mpv's film as they do
/// for FFmpeg's).
///
/// **A band whose player is not on screen is left alone**: a collapsed pin has no band for
/// anybody else's window to stand in.
pub(super) fn ensure_pinned_sibling_box(content: ScreenRegion) {
    // **A film host is placed at the band rather than moved with the pin's window.** A host of the
    // desktop's is a window of its own at the band; a child host is moved by the compositor with the
    // pin's window and is only re-measured inside it, which is what `place_the_pin_film_host` does
    // for either (see `the_film_host_box`): the band it is placed at is the band the pin stands
    // at, and the picture in it is the one placement's from there.
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        unsafe { pin_film_host::place_the_pin_film_host(content) };
        return;
    }

    if pin_is_collapsed() {
        return;
    }

    if video_process_image() == MPV_IMAGE_NAME {
        let hwnd_val = VIDEO_HWND.load(Ordering::SeqCst);
        if hwnd_val == 0 {
            return;
        }
        let hwnd = HWND(hwnd_val as *mut _);
        unsafe {
            if !IsWindow(hwnd).as_bool() {
                return;
            }
            // Moved without a raise: `SWP_NOZORDER` leaves the order alone, so the pin stays
            // over the film it was standing over and no frame puts the film over the chrome.
            //
            // **And a pin that does not hold the front puts the film *under it* while it moves
            // it.** The order still travels with the box — the pair keeps its place in the desktop
            // — but the film is put directly below the pin, which is where the chrome is over it
            // and where an mpv window adopted from a hover stops being a topmost one (see
            // `put_player_under_the_pin`). A pin that holds the front keeps the old arrangement:
            // its film holds its own band up and the pin stands over it.
            if pin_holds_the_front() {
                // A film already in the band is moved without a raise: `SWP_NOZORDER` leaves the
                // order alone, and raising the film first is the band over the pin's chrome for a
                // frame (see `place_player_window`). A film the band is being asked for — the pin
                // owes the front again after a press gave it back, and the film was put under it
                // then — is put in it below the pin itself, which is the same order the two keep
                // once the film is in the band, and is one call rather than a raise of each.
                let already = window_holds_the_topmost_band(hwnd);
                let pin = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
                let insert_after = if already || pin.is_invalid() {
                    HWND_TOPMOST
                } else {
                    pin
                };
                let _ = SetWindowPos(
                    hwnd,
                    insert_after,
                    content.0,
                    content.1,
                    (content.2 - content.0).max(1),
                    (content.3 - content.1).max(1),
                    if already {
                        SWP_NOACTIVATE | SWP_NOZORDER | SWP_SHOWWINDOW
                    } else {
                        SWP_NOACTIVATE | SWP_SHOWWINDOW
                    },
                );
            } else {
                let _ = SetWindowPos(
                    hwnd,
                    player_insert_after(),
                    content.0,
                    content.1,
                    (content.2 - content.0).max(1),
                    (content.3 - content.1).max(1),
                    SWP_NOACTIVATE | SWP_SHOWWINDOW,
                );
            }
        }
        return;
    }

    let _ = ensure_video_window_topmost(
        content.0,
        content.1,
        (content.2 - content.0).max(1),
        (content.3 - content.1).max(1),
    );
}
