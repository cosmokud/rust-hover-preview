//! Caret state and key handling for a pinned text page (read-only; the file is never modified).
//!
//! CONTRACT: the page is a document. `↑`/`↓` keep the aimed column across short lines; `←`/`→`
//! cross line ends; Ctrl+arrow moves by word; Home/End are line ends, Ctrl+Home/End document ends;
//! PgUp/PgDn are a screenful and keep the column (`src/text/text_preview/caret.rs::moved`).
//! Shift extends from the selection anchor, a bare move collapses it (`settle`). Scrolling only
//! keeps the caret visible (`TextPreviewState::scroll_to_show`, 2-line lead).
//!
//! CONTRACT: read-only — typed chars, Backspace, Delete, Ctrl+X/V change nothing (`window_proc`
//! swallows them); Ctrl+A/C, press/drag/double-press and Ctrl+F belong to `text_selection` /
//! `text_find`.
//!
//! CONTRACT: caret keys and bar need `holds_a_page() && page_has_focus()`. A pin starts unfocused
//! (`src/ui/preview_window/load.rs::painted_text_media`), so walk keys step the folder via
//! `pin_command_request`; a body press focuses (`text_selection::begin_text_selection`), a caption
//! band press unfocuses (`src/ui/preview_window/pin_input.rs` -> `unfocus_page`, the only caller).
//! Unfocus keeps caret/goal/selection; it only hides the bar and returns keys to the folder walk.
//!
//! ORDER: `src/ui/preview_window/window_proc.rs::{pinned_key_command, hook_pin_key_command}`
//! queues `PinCommand`; tick `pin_command_request` -> `command_move` notes a `CaretMove`; `settle`
//! later same tick resolves moves and scrolls/repaints (same split as `text_find::note`/`settle`).

use super::*;

/// One queued caret move with the `Shift` state captured at press time.
/// WHY: `settle` runs later; a Shift released between press and tick must not collapse the move.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct CaretMove {
    pub(super) motion: text_preview::Motion,
    pub(super) extend: bool,
}

/// Maps a `PinCommand` to the caret move it asks for; `Some(())` = the page took the key
/// (consumed in `src/ui/preview_window/pin_geometry.rs::pin_command_request`), `None` leaves it to
/// the folder walk / playlist band.
///
/// CONTRACT: `None` when `!holds_a_page() || !page_has_focus()`, when `visible_lines()` fails
/// (poisoned lock/no `text_state`), or for non-caret commands. Table: `CaretUp`/`CaretDown` ->
/// `Up`/`Down`; `Previous`/`Next` -> `Left`/`Right` (Ctrl: `WordLeft`/`WordRight`); `PageTop`/
/// `PageBottom` -> `LineStart`/`LineEnd` (Ctrl: `DocumentStart`/`DocumentEnd`); `PageBack`/`PageOn`
/// -> `ScreenUp`/`ScreenDown(visible_lines)`.
///
/// GOTCHA: `PinCommand` is already the mapped key (`VK_LEFT` -> `Previous`, `VK_PRIOR` ->
/// `PageBack` in `src/ui/preview_window/window_proc.rs::pinned_key_command`), carries no
/// modifiers, so `text_find::Modifiers::polled` is read here. No editing command exists here (see
/// module doc).
pub(super) fn command_move(command: PinCommand) -> Option<()> {
    // Unfocused or no held page -> `None`: `pin_command_request` then answers the command as
    // the folder walk / playlist band (the page has no keys of its own until focused).
    if !holds_a_page() || !page_has_focus() {
        return None;
    }

    let text_find::Modifiers { shift, control } = text_find::Modifiers::polled();
    let screen = visible_lines()?;
    let motion = match command {
        PinCommand::CaretUp => text_preview::Motion::Up,
        PinCommand::CaretDown => text_preview::Motion::Down,
        PinCommand::Previous => {
            if control {
                text_preview::Motion::WordLeft
            } else {
                text_preview::Motion::Left
            }
        }
        PinCommand::Next => {
            if control {
                text_preview::Motion::WordRight
            } else {
                text_preview::Motion::Right
            }
        }
        PinCommand::PageTop => {
            if control {
                text_preview::Motion::DocumentStart
            } else {
                text_preview::Motion::LineStart
            }
        }
        PinCommand::PageBottom => {
            if control {
                text_preview::Motion::DocumentEnd
            } else {
                text_preview::Motion::LineEnd
            }
        }
        PinCommand::PageBack => text_preview::Motion::ScreenUp(screen),
        PinCommand::PageOn => text_preview::Motion::ScreenDown(screen),
        _ => return None,
    };

    note(CaretMove {
        motion,
        extend: shift,
    });

    Some(())
}

/// `TextPreviewState::visible_lines` — screenful step for PgUp/PgDn; `None` if state/lock lost.
fn visible_lines() -> Option<usize> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .map(|state| state.visible_lines)
    })
}

/// Queues a caret move on `TextPreviewState::pending_caret` for `settle` later in the same tick;
/// no document read or paint here. Same note-then-settle split as `text_find::note`.
pub(super) fn note(movement: CaretMove) {
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.pending_caret.push(movement);
        }
    }
}

/// Whether the on-screen pin holds a text page: `TEXT_PREVIEW_HOLDING` (published by
/// `src/ui/preview_window/pointer.rs::publish_pointer_hold`, cleared by `clear_pointer_hold`) AND
/// non-empty `text_state.lines`. CONTRACT: focus is separate (`page_has_focus`), `command_move`
/// needs both. ORDER: flag before lock so non-text pins skip it; `false` on poisoned lock.
pub(super) fn holds_a_page() -> bool {
    if !TEXT_PREVIEW_HOLDING.load(Ordering::Acquire) {
        return false;
    }

    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| !state.lines.is_empty())
        })
        .unwrap_or(false)
}

/// Whether the held text page has keyboard focus (`TextPreviewState::focused`), required with
/// `holds_a_page` for caret keys/bar. CONTRACT: set only by `text_selection::begin_text_selection`
/// (body press), cleared only by `unfocus_page` (caption band); new pages start unfocused
/// (`src/ui/preview_window/load.rs::painted_text_media`). Focus does not clear caret/goal/selection.
pub(super) fn page_has_focus() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.focused)
        })
        .unwrap_or(false)
}

/// Caption-band press handler (`src/ui/preview_window/pin_input.rs`, `y < caption.height`, only
/// caller): clears `TextPreviewState::focused` only — caret, goal, selection and blink phase are
/// kept; the bar stops drawing (`caret_mark`) and caret keys return to the folder walk.
pub(super) fn unfocus_page() {
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.focused = false;
        }
    }
}

/// Applies every queued caret move and scrolls/repaints.
///
/// ORDER: snapshot under `CURRENT_MEDIA` (empty queue -> return; queue is drained even if a later
/// step bails); `drawn_lines_held` once per batch (empty lines -> return, moves dropped); resolve
/// moves in press order via `text_preview::moved` from the previous place/kept goal. `extend` moves
/// build `Selection { anchor, caret }` from the pre-batch `selection.anchor` (or the move's own
/// place if none); bare moves set `selection = None`. Re-lock, store `caret`/`caret_goal`/
/// `selection`, restart blink solid, then scroll (`scroll_to_show` != `first_line` ->
/// `scroll_text_preview`) or repaint (`render_layered_preview`).
///
/// INVARIANT: `CURRENT_MEDIA` not held across `drawn_lines_held`/`moved` (paint takes it too).
/// GOTCHA: no no-op path — every non-empty batch scrolls or repaints. SAFETY: `hwnd` must be a
/// valid preview window handle for `scroll_text_preview`/`render_layered_preview`.
pub(super) unsafe fn settle(hwnd: HWND) {
    let Some((path, options, moves, visible, first_line, selection)) =
        CURRENT_MEDIA.lock().ok().and_then(|mut media| {
            let state = media.as_mut()?.text_state.as_mut()?;
            if state.pending_caret.is_empty() {
                return None;
            }

            Some((
                state.path.clone(),
                state.options,
                std::mem::take(&mut state.pending_caret),
                state.visible_lines,
                state.first_line,
                state.selection,
            ))
        })
    else {
        return;
    };

    // Held-first: `drawn_lines_held` returns the cached page (`document_held`), falling back to a
    // read only on a cache miss; moves resolve against that page.
    let lines = text_preview::drawn_lines_held(&path, options);
    if lines.is_empty() {
        return;
    }

    // Lock released: `drawn_lines_held`/`moved` run outside `CURRENT_MEDIA`, which painting also
    // locks (`render_layered_preview_at`, `scroll_text_preview`).
    let mut caret = caret_now();
    let mut goal = caret_goal_now();
    let mut next = None;

    for movement in moves {
        let (place, kept) = text_preview::moved(
            &lines,
            caret.unwrap_or((first_line, 0)),
            movement.motion,
            goal,
        );
        let extended = if movement.extend {
            let anchor = selection.map_or(place, |selection| selection.anchor);
            Some(text_preview::Selection {
                anchor,
                caret: place,
            })
        } else {
            None
        };

        caret = Some(place);
        goal = kept;
        next = Some((place, extended, movement.extend));
    }

    let Some((place, extended, _)) = next else {
        return;
    };

    // Commit the batch: caret at the last move's place, kept goal column, selection grown or
    // collapsed, blink restarted solid, then scroll only if the caret is off-screen.
    let scrolled = {
        let Ok(mut media) = CURRENT_MEDIA.lock() else {
            return;
        };
        let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) else {
            return;
        };

        state.caret = Some(place);
        state.caret_goal = goal;
        state.selection = extended;
        // Solid after every move so the bar is visible at once (`CaretBlink::restart`).
        state
            .caret_blink
            .restart(Instant::now(), text_find::caret_blink());

        state
            .scroll_to_show(place)
            .filter(|line| *line != state.first_line)
    };

    match scrolled {
        Some(line) => scroll_text_preview(hwnd, line),
        None => {
            // Caret already on screen: pixels did not scroll, so repaint only; the bar is an
            // overlay from `caret_mark` drawn by `paint_pin_caret`
            // (`src/text/pin_chrome/page_marks.rs::paint_text_caret`). GOTCHA: `visible` is
            // unused here (`let _ = visible` silences the warning).
            let _ = visible;
            render_layered_preview(hwnd);
        }
    }
}

/// The page's stored caret place (`TextPreviewState::caret`), if any.
pub(super) fn caret_now() -> Option<text_preview::Place> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .and_then(|state| state.caret)
    })
}

/// The aimed column for the next vertical move (`TextPreviewState::caret_goal`), if any.
fn caret_goal_now() -> Option<usize> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .and_then(|state| state.caret_goal)
    })
}

/// Caret overlay for this frame: `None` with no focused text state, or no non-empty selection and
/// no caret. CONTRACT: non-empty selection -> solid (`lit = true`) at its `caret` end; else
/// `state.caret` with `lit = caret_blink.lit()`. Callers filter on `lit` — a dark blink half is
/// `Some(TextCaret { lit: false })`, not `None`.
pub(super) fn caret_mark() -> Option<text_preview::TextCaret> {
    let media = CURRENT_MEDIA.lock().ok()?;
    let state = media.as_ref()?.text_state.as_ref()?;

    // Unfocused page hides the bar even if a caret/selection is stored; the selection wash is
    // painted into the frame pixels independently and stays drawn.
    if !state.focused {
        return None;
    }

    let selection = state.selection.filter(|selection| !selection.is_empty());
    let at = match selection {
        Some(selection) => selection.caret,
        None => state.caret?,
    };
    let lit = selection.is_some() || state.caret_blink.lit();

    Some(text_preview::TextCaret { at, lit })
}

/// Whether the page can draw a blinking bar: focused, `caret` set, no non-empty selection (solid).
/// Read-only (no `CaretBlink::advance`); used by
/// `src/ui/preview_window/pin_chrome_layout.rs::the_pin_asks_the_pointer` for the short cadence.
pub(super) fn a_caret_is_blinking() -> bool {
    let Ok(media) = CURRENT_MEDIA.lock() else {
        return false;
    };
    let Some(state) = media.as_ref().and_then(|media| media.text_state.as_ref()) else {
        return false;
    };

    state.focused
        && state.caret.is_some()
        && !state
            .selection
            .is_some_and(|selection| !selection.is_empty())
}

/// Advances the page caret blink (`CaretBlink::advance`), returning `true` only on a phase flip
/// (repaint owed). Guards: unfocused, no caret, or non-empty selection -> `false` without
/// advancing. Called from the tick after `settle` (`src/ui/preview_window/event_loop.rs`) and
/// `text_find::settle` when no edit is pending.
pub(super) fn the_caret_turned() -> bool {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return false;
    };
    let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) else {
        return false;
    };
    // Same guard as `a_caret_is_blinking`: no blinking bar -> do not advance or repaint.
    if !state.focused
        || state.caret.is_none()
        || state
            .selection
            .is_some_and(|selection| !selection.is_empty())
    {
        return false;
    }

    state
        .caret_blink
        .advance(Instant::now(), text_find::caret_blink())
}
