//! Find bar over a pinned text page: query field, matches, and the key/press roads that edit them.
//!
//! CONTRACT: the bar is `FindState` on the page's `TextPreviewState`
//! (`src/ui/preview_window/media_types.rs`), not a window. The card is painted into the pin's own
//! band pixels (`src/ui/preview_window/paint.rs::paint_pin_find_bar` ->
//! `pin_chrome::paint_find_bar`), with no strip window
//! (contrast `src/ui/preview_window/pin_chrome_strips.rs`) and no Win32 caret.
//!
//! ORDER: window procedure queues edits (`note`, `key_edit`, `typed_character`, `press`, `drag`)
//! into `FindState::pending`; the tick's `settle` drains and applies them and runs the search.
//! WHY queued: a window procedure may not style the document, and the tick is what may take the
//! page lock.
//!
//! GOTCHA: while the bar is up the keyboard hook must stand down —
//! `crate::app::seam::publish_find_bar_up` publishes `PIN_FIND_BAR_UP`, and
//! `src/shell/key_input.rs::the_pin_answers_key` returns `PassedOn` for every key — because a key
//! the hook swallowed would never become the `WM_CHAR` the query types from. Keys therefore arrive
//! in `src/ui/preview_window/window_proc.rs` and only `key_edit_with` reads them; the old
//! hook-command key table ate `Space`/`T` before a `WM_CHAR` could exist.
//!
//! XREF: `FindHighlights` (`src/text/text_preview/frame.rs`) feeds the match highlights that
//! `text_preview` paints; `pin_chrome::paint_find_bar` paints the card.

use super::*;

/// Hold-to-repeat timing for the two step chevrons: delay before the first repeat, then step
/// interval. UNIT: ms (`take_the_press` sets `due = now + HOLD_DELAY_MS`; `step_the_hold` steps every
/// `HOLD_REPEAT_MS`). WHY: a held chevron repeats like a held key; the press itself already queued
/// one step (`press`).
pub(super) const HOLD_DELAY_MS: u64 = 350;
pub(super) const HOLD_REPEAT_MS: u64 = 90;
/// Max repeat steps one tick may push after a stall (`step_the_hold`). WHY: the repeat is a cadence
/// and not a budget; after the cap `due` resets to now + `HOLD_REPEAT_MS` instead of bursting.
const HOLD_CATCH_UP: usize = 3;

/// Max queries kept in the run's find history (`SEARCHED`), and the cap `remember_the_query`
/// truncates to. Walked by `↑`/`↓` (`step_the_history`): newest first, a re-searched existing query
/// moves to the front rather than duplicating.
const HISTORY_LIMIT: usize = 50;

/// Queries this run has searched, newest first: the history `↑`/`↓` walk (`step_the_history`).
/// WHY run-global (`Lazy<Mutex<Vec<String>>>`), not page state: the next page's
/// `TextPreviewState` starts with `FindState::default()`, and
/// `src/ui/preview_window/pin_install.rs::keep_text_place` copies only
/// `first_line`/`selection`/`font_scale_percent` when media changes, so page-local history would
/// empty on every file step; an editor's find widget keeps one per session.
static SEARCHED: Lazy<Mutex<Vec<String>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Clear the run-shared `SEARCHED` history; `#[cfg(test)]` only, so history tests start clean.
#[cfg(test)]
pub(super) fn forget_the_history() {
    if let Ok(mut searched) = SEARCHED.lock() {
        searched.clear();
    }
}

/// Commit a finished query to the run's history (`SEARCHED`): called by the `FindEdit::Step`,
/// `ClearOrClose` (non-empty query) and `Close` arms of `take_settled`.
/// CONTRACT: trims the query; empty -> no-op; an equal existing entry is removed and re-inserted at
/// index 0; truncated to `HISTORY_LIMIT`; poisoned lock -> no-op.
fn remember_the_query(query: &str) {
    let query = query.trim();
    if query.is_empty() {
        return;
    }

    let Ok(mut searched) = SEARCHED.lock() else {
        return;
    };
    searched.retain(|kept| kept != query);
    searched.insert(0, query.to_string());
    searched.truncate(HISTORY_LIMIT);
}

/// Step the query field through `SEARCHED` history: `delta < 0` = older (`↑`), `delta > 0` = newer
/// (`↓`, toward the saved draft).
///
/// CONTRACT: empty history or poisoned lock -> no-op. First step back (`history_at == None`,
/// `delta < 0`) saves current field text in `history_draft`, then seeds `history[0]`; `delta > 0`
/// at `None` is a no-op (already at the draft). Stepping back past the oldest entry stays on it
/// (`history.get` is `None` -> no change). Stepping forward past index 0 (`next < 0`) restores the
/// draft (empty -> `clear()`, else `seed` + `select_all`) and sets `history_at = None`.
/// UNIT/ORDER: index grows older (`next = at - delta`); seeded entries are whole, single-line
/// (`Field::seed` cuts at the first line break) and fully selected, so the next char replaces them.
fn step_the_history(find: &mut FindState, delta: i32) {
    let history = SEARCHED
        .lock()
        .map(|searched| searched.clone())
        .unwrap_or_default();
    if history.is_empty() {
        return;
    }

    let Some(at) = find.history_at else {
        // `↓` with no step back in progress: already at the draft end of the list.
        if delta > 0 {
            return;
        }

        find.history_draft = Some(find.field.text().to_string());
        if !find.field.seed(&history[0]) {
            return;
        }
        find.history_at = Some(0);
        return;
    };

    // `delta` is `-1` for `↑` (older); the list is newest-first, so older is a higher index.
    let next = at as i32 - delta;
    if next < 0 {
        // A step forward past the newest entry (index 0 -> `next < 0`) restores the saved draft.
        let draft = find.history_draft.take().unwrap_or_default();
        if draft.is_empty() {
            find.field.clear();
        } else {
            find.field.seed(&draft);
            find.field.select_all();
        }
        find.history_at = None;
        return;
    }

    let Some(entry) = history.get(next as usize) else {
        return;
    };
    if find.field.seed(entry) {
        find.history_at = Some(next as usize);
    }
}

/// Whether the find bar is open in the media on screen (`CURRENT_MEDIA.text_state.find.open`);
/// poisoned lock, no media or no text page -> `false`.
pub(super) fn is_open() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.find.open)
        })
        .unwrap_or(false)
}

/// Single answer for the find card: geometry (`pin_chrome::FindBar`), paint state
/// (`pin_chrome::FindBarPaint`) and `dpi`.
/// CONTRACT: built from the pin and page state by `find_bar`/`find_bar_over`, never from the paint,
/// and asked by both paint (`src/ui/preview_window/paint.rs::paint_pin_find_bar`) and hit-testing
/// (`press`, `drag`) so the drawn card is the card a hand answers; same rule as the volume popup
/// (`src/ui/preview_window/pin_input.rs::pinned_volume_geometry`).
pub(super) struct FindBarPlacement {
    pub(super) card: pin_chrome::FindBar,
    pub(super) state: pin_chrome::FindBarPaint,
    /// Card render scale in DPI. UNIT: same pixel space as `pin_chrome::query_index_at` columns, so a
    /// press `x` becomes a query byte index at the scale the glyphs were drawn at.
    pub(super) dpi: u32,
}

/// Find card for the standing pin, or `None` when there is no pin, it is collapsed, the media has no
/// text page, or the bar is closed (see `find_bar_over`).
pub(super) fn find_bar() -> Option<FindBarPlacement> {
    let pinned = pin_state()?;
    find_bar_over(pinned.pin()?)
}

/// `find_bar` for a pin already held: takes `&PinnedPreview` instead of re-locking `pin_state`.
/// WHY: the tick reaches this through `hover_over` while holding the pin guard
/// (`src/ui/preview_window/pin_chrome_layout.rs::refresh_pin_chrome`); `std::sync::Mutex` is not
/// reentrant, so a second `pin_state()` on the same thread deadlocks the window.
fn find_bar_over(pin: &PinnedPreview) -> Option<FindBarPlacement> {
    let (page_top, dpi) = {
        if pin.collapsed {
            return None;
        }

        let (top, _) = pinned_media_band_rows(pin);
        (top, pin.dpi)
    };

    let media = CURRENT_MEDIA.lock().ok()?;
    let state = media.as_ref()?.text_state.as_ref()?;
    let find = &state.find;
    if !find.open {
        return None;
    }

    Some(FindBarPlacement {
        // Count column is sized from the count text itself (`1210/19000` is wider than the
        // `FIND_BAR_COUNT_WIDTH` floor), taking width from the query rather than clipping digits
        // (`pin_chrome::find_bar_layout`).
        card: pin_chrome::find_bar_layout(
            state.width as i32,
            state.height as i32,
            page_top,
            dpi,
            &pin_chrome::find_bar_count_text(find.current, find.matches.len()),
            // `scrollbar`: a page with a scrollbar reserves that column, so the card sits clear of it
            // (`pin_chrome::find_bar_layout`).
            state.scrollbar.is_some(),
        ),
        state: pin_chrome::FindBarPaint {
            query: find.field.text().to_string(),
            caret: find.field.caret(),
            anchor: find.field.anchor(),
            caret_lit: find.blink.lit(),
            current: find.current,
            total: find.matches.len(),
            case_sensitive: find.case_sensitive,
            whole_word: find.whole_word,
            hovered: find.hovered,
            pressed: find.pressed,
        },
        dpi,
    })
}

/// Press at window `(x, y)` on the find card; returns `true` iff the press landed on the card
/// (`FindBar::holds`), in which case it never reaches the page under it.
///
/// CONTRACT: always calls `take_the_press(part)` first (pressed visual + chevron hold). Then a
/// `FindBarPart` control queues its `FindEdit` via `note` (`Case`, `WholeWord`, `Previous`/`Next`
/// -> `Step(±1)`, `Close`); a press in the query (`holds_query`, no part) goes to
/// `press_the_field`; the rest of the card face does nothing. Edits are queued, not run — the
/// search styles the document and only the tick may (`settle`).
pub(super) fn press(x: i32, y: i32) -> bool {
    let Some(placed) = find_bar() else {
        return false;
    };
    if !placed.card.holds(x, y) {
        return false;
    }

    let part = placed.card.part_at(x, y);
    take_the_press(part);

    match part {
        Some(pin_chrome::FindBarPart::Case) => note(FindEdit::ToggleCase),
        Some(pin_chrome::FindBarPart::WholeWord) => note(FindEdit::ToggleWholeWord),
        Some(pin_chrome::FindBarPart::Previous) => note(FindEdit::Step(-1)),
        Some(pin_chrome::FindBarPart::Next) => note(FindEdit::Step(1)),
        Some(pin_chrome::FindBarPart::Close) => note(FindEdit::Close),
        None if placed.card.holds_query(x, y) => press_the_field(&placed, x, y),
        None => {}
    }

    true
}

/// Press inside the query field: caret at the character under `x`, word under it on a double press,
/// or selection extended from the anchor when `Shift` is down.
///
/// CONTRACT: `x` maps to a byte index through `pin_chrome::query_index_at`, which uses the run the
/// field's caret scrolls to — a query wider than the field would otherwise land on the wrong
/// character. Double click is read from `click_run` time/box
/// (`src/ui/preview_window/pin_input.rs::within_double_click`), because the pin window class has no
/// `CS_DBLCLKS` (`src/ui/preview_window/pin_real_window.rs`): the second press is another
/// `WM_LBUTTONDOWN`, same road as a page double press (`text_selection::begin_text_selection`).
/// `run >= 2` takes the word (`Field::word_at`; 3rd+ press repeats the word — the one-line query
/// has no line step). Also sets `FindFocus::Field` and `dragging = true`, restarts the blink solid.
fn press_the_field(placed: &FindBarPlacement, x: i32, y: i32) {
    let now = Instant::now();
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return;
    };
    let Some(find) = media
        .as_mut()
        .and_then(|media| media.text_state.as_mut())
        .map(|state| &mut state.find)
        .filter(|find| find.open)
    else {
        return;
    };

    // A press in the query focuses the field: a following `Ctrl`+`C` copies the query (`FindFocus`).
    find.focused = FindFocus::Field;

    let at = pin_chrome::query_index_at(
        &placed.card,
        find.field.text(),
        find.field.caret(),
        x,
        placed.dpi,
    );
    let run = find
        .click_run
        .filter(|(then, was, _)| within_double_click(*then, *was, now, (x, y)))
        .map_or(1, |(_, _, presses)| presses.saturating_add(1));
    find.click_run = Some((now, (x, y), run));

    match (run, text_selection::shift_is_down()) {
        // Second press takes the word run (`Field::word_at` -> `text_preview::run_at`: alphanumeric + `_`
        // is one run, whitespace one run, contiguous marks one run e.g. `->`); third+ takes the same word
        // again — the query is one line, so there is no whole-line step.
        (2.., _) => {
            let (start, end) = find.field.word_at(at);
            find.field.place_caret(start, false);
            find.field.place_caret(end, true);
        }
        (_, true) => find.field.place_caret(at, true),
        (_, false) => find.field.place_caret(at, false),
    }

    find.dragging = true;
    find.blink.restart(now, caret_blink());
}

/// Continue a press in the query field: extend the selection to the place under the pointer
/// (`place_caret_changed`), returning whether the card changed.
/// CONTRACT: `false` when no card/drag or poisoned lock; a move that clamps to the caret's current
/// character boundary returns `false`, so most drag messages repaint nothing. Caller repaints on
/// `true`: `src/ui/preview_window/window_proc.rs` (`WM_MOUSEMOVE`). A `true` also restarts blink.
pub(super) fn drag(x: i32) -> bool {
    let Some(placed) = find_bar() else {
        return false;
    };

    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return false;
    };
    let Some(find) = media
        .as_mut()
        .and_then(|media| media.text_state.as_mut())
        .map(|state| &mut state.find)
        .filter(|find| find.open && find.dragging)
    else {
        return false;
    };

    let at = pin_chrome::query_index_at(
        &placed.card,
        find.field.text(),
        find.field.caret(),
        x,
        placed.dpi,
    );
    let changed = find.field.place_caret_changed(at, true);
    if changed {
        find.blink.restart(Instant::now(), caret_blink());
    }
    changed
}

/// Caret blink half-period in ms: `GetCaretBlinkTime` (system caret rate), falling back to 530 ms
/// when it returns 0 or `u32::MAX`; clamped to >= 1 ms.
pub(super) fn caret_blink() -> Duration {
    const ORDINARY_BLINK_MS: u64 = 530;

    let asked = unsafe { GetCaretBlinkTime() };
    let millis = u64::from(asked);
    let fallback = if millis == 0 || asked == u32::MAX {
        ORDINARY_BLINK_MS
    } else {
        millis
    };

    Duration::from_millis(fallback.max(1))
}

/// Hover on the find card for a pin: sets `hovered` to `part_at(x, y)` and returns whether that
/// `Option<FindBarPart>` changed.
/// CONTRACT: only a change of `hovered` (control lit/unlit or switched control) returns `true`; a
/// move staying on the same control, or off the card while nothing was lit, returns `false`.
/// WHY: a repaint here is a band copy of the whole page frame; callers repaint on this answer
/// (`src/ui/preview_window/pin_input.rs::pinned_mouse_move` and the tick's `refresh_pin_chrome`).
pub(super) fn hover(x: i32, y: i32) -> bool {
    let Some(pinned) = pin_state() else {
        return false;
    };
    match pinned.pin() {
        Some(pin) => hover_over(pin, x, y),
        None => false,
    }
}

/// `hover` for a pin already held, called by the tick's `refresh_pin_chrome` under the pin guard
/// (see `find_bar_over`); the caller passes `(-1, -1)` outside the window to clear hover.
pub(super) fn hover_over(pin: &PinnedPreview, x: i32, y: i32) -> bool {
    let Some(placed) = find_bar_over(pin) else {
        return false;
    };
    let part = placed.card.part_at(x, y);

    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return false;
    };
    let Some(find) = media
        .as_mut()
        .and_then(|media| media.text_state.as_mut())
        .map(|state| &mut state.find)
    else {
        return false;
    };
    if find.hovered == part {
        return false;
    }

    find.hovered = part;
    true
}

/// Whether the card holds a press: a control under the hand (`pressed`) or a field drag
/// (`dragging`). Caller: `src/ui/preview_window/window_proc.rs` (`WM_LBUTTONDOWN`) takes `SetCapture`
/// while true so the release returns to this window; `release` clears all three.
pub(super) fn a_control_is_held() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.find.pressed.is_some() || state.find.dragging)
        })
        .unwrap_or(false)
}

/// Release of a card press: clears `pressed`/`dragging`/`hold` and returns whether any was set.
/// Caller: `src/ui/preview_window/window_proc.rs` (`WM_LBUTTONUP`, `WM_CAPTURECHANGED`) treats
/// `true` as the card's release (release capture, repaint, swallow) rather than the page's.
pub(super) fn release() -> bool {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return false;
    };
    let Some(find) = media
        .as_mut()
        .and_then(|media| media.text_state.as_mut())
        .map(|state| &mut state.find)
    else {
        return false;
    };

    let held = find.pressed.take().is_some();
    let dragging = std::mem::replace(&mut find.dragging, false);
    let stepping = find.hold.take().is_some();
    held || dragging || stepping
}

/// Record a press on `part` (a control, or `None` for the card face): sets `pressed = part` until
/// `release`, and for `Previous`/`Next` arms `Hold` (`delta` ±1, `due = now + HOLD_DELAY_MS`) plus
/// `crate::app::seam::wake_preview_loop`. `Case`/`WholeWord`/`Close` are one-shot: `hold = None`.
/// ORDER: `press` queues the press's own `Step` right after this call (`note`); this only arms the
/// repeats that `settle` -> `step_the_hold` turns into `FindEdit::Step`. No-op when bar closed.
fn take_the_press(part: Option<pin_chrome::FindBarPart>) {
    let mut repeating = false;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(find) = media
            .as_mut()
            .and_then(|media| media.text_state.as_mut())
            .map(|state| &mut state.find)
            .filter(|find| find.open)
        {
            find.pressed = part;
            find.hold = match part {
                Some(
                    held @ (pin_chrome::FindBarPart::Previous | pin_chrome::FindBarPart::Next),
                ) => {
                    repeating = true;
                    Some(Hold {
                        delta: if held == pin_chrome::FindBarPart::Previous {
                            -1
                        } else {
                            1
                        },
                        due: Instant::now() + Duration::from_millis(HOLD_DELAY_MS),
                    })
                }
                _ => None,
            };
        }
    }

    if repeating {
        wake_preview_loop();
    }
}

/// Tick hook for a held chevron: pushes `FindEdit::Step(delta)` for each repeat due at `now`, at most
/// `HOLD_CATCH_UP` per call, then advances `hold.due`.
/// CONTRACT: one step per `HOLD_REPEAT_MS` starting at `hold.due`; if steps are still due at the cap
/// `due` resets to `now + HOLD_REPEAT_MS` rather than bursting later. `now` is a parameter so tests
/// can drive a clock; production caller is `settle` (each tick, and the pin menu's Find press).
/// ORDER: runs first in `settle`, before queued edits are drained, so repeats take the same
/// `FindEdit::Step` road as keys/presses. The pinned loop's wait while the bar is open is capped at
/// `STATIC_PIN_WAIT_MS` (`src/ui/preview_window/tick.rs`) through `the_pin_asks_the_pointer`
/// (`src/ui/preview_window/pin_chrome_layout.rs::the_pin_asks_the_pointer`, which consults
/// `text_find::is_open()`), which bounds repeat jitter.
pub(super) fn step_the_hold(now: Instant) {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return;
    };
    let Some(find) = media
        .as_mut()
        .and_then(|media| media.text_state.as_mut())
        .map(|state| &mut state.find)
    else {
        return;
    };
    let Some(hold) = find.hold.as_ref() else {
        return;
    };

    let (delta, mut due) = (hold.delta, hold.due);
    let mut steps = 0;
    while due <= now && steps < HOLD_CATCH_UP {
        find.pending.push(FindEdit::Step(delta));
        due += Duration::from_millis(HOLD_REPEAT_MS);
        steps += 1;
    }
    // Stall catch-up: after `HOLD_CATCH_UP` steps, missed repeats are dropped and the cadence resets to
    // now + `HOLD_REPEAT_MS`.
    if due <= now {
        due = now + Duration::from_millis(HOLD_REPEAT_MS);
    }

    if let Some(hold) = find.hold.as_mut() {
        hold.due = due;
    }
}

/// Open the find bar over the pinned text page, or refocus an already open bar. Entry points:
/// `Ctrl`+`F` poll (`pinned_find_requested`, called each tick) and the pin menu's Find row
/// (`src/ui/preview_window/pin_menu.rs::text_menu_row_press`).
///
/// CONTRACT:
/// - Always: `focused = FindFocus::Field`; `history_at = None`, `history_draft = None` (the query is
///   a fresh search, not a history step); blink restarted solid.
/// - Bar already open: `the_pages_selection()` seed accepted by `Field::seed` -> queue
///   `FindEdit::SearchAgain`; otherwise `Field::select_all` only (no search).
/// - Bar closed: `open = true`; same seed-else-`select_all`; always queue `SearchAgain`, so the query
///   the bar was left holding is searched again from `state.first_line` (`settle` ->
///   `current_at_or_after`). Matches do not survive a close (`FindState`).
/// - `Field::seed` replaces the query with the selection's first line, capped at `QUERY_LIMIT`,
///   fully selected: the next typed char replaces it (a seed is not an append).
pub(super) fn open_text_find() {
    // Read before locking `CURRENT_MEDIA` below: `the_pages_selection` takes that lock itself and
    // reads the document rather than the bar's state.
    let seed = the_pages_selection();

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        let Some(find) = media
            .as_mut()
            .and_then(|media| media.text_state.as_mut())
            .map(|state| &mut state.find)
        else {
            return;
        };

        find.focused = FindFocus::Field;
        // A query put in the bar is a new search, not a history step: clear any history position and draft.
        find.history_at = None;
        find.history_draft = None;

        if find.open {
            // Bar already open: a non-empty seed replaces the query and re-searches; no seed only selects the
            // held query so the next character replaces it.
            if seed.is_some_and(|text| find.field.seed(&text)) {
                find.pending.push(FindEdit::SearchAgain);
            } else {
                find.field.select_all();
            }
        } else {
            find.open = true;
            // Bar opened: seed the page selection if any (replacing the held query), else select the held query;
            // either way `SearchAgain` re-runs the search from `state.first_line`.
            if !seed.is_some_and(|text| find.field.seed(&text)) {
                find.field.select_all();
            }
            find.pending.push(FindEdit::SearchAgain);
        }
        find.blink.restart(Instant::now(), caret_blink());
    }
}

/// Page selection as text, or `None` when the page has no non-empty selection or focus is in the
/// query: the seed `open_text_find` puts in the field.
///
/// CONTRACT: `None` while `find.open && find.focused != FindFocus::Page` — a selection left in the
/// page under a bar the reader is typing in is stale, and `Ctrl`+`F` from the field asks for the
/// field; a page press/drag sets `FindFocus::Page`, so then the selection is the new thing to find.
/// UNIT: `state.selection` is document coordinates `(line, char)`, so a selection reaching past the
/// viewport is seeded whole; read via `text_preview::text_of` (document lines, not frame rows).
/// ORDER: locks `CURRENT_MEDIA` itself; call before `open_text_find` takes that lock.
fn the_pages_selection() -> Option<String> {
    let (path, options, selection) = CURRENT_MEDIA.lock().ok().and_then(|media| {
        let media = media.as_ref()?;
        let state = media.text_state.as_ref()?;
        if state.find.open && state.find.focused != FindFocus::Page {
            return None;
        }

        state
            .selection
            .filter(|selection| !selection.is_empty())
            .map(|selection| (state.path.clone(), state.options, selection))
    })?;

    text_preview::text_of(&path, options, selection)
}

/// Queue one `FindEdit` into `FindState::pending` for the tick (`settle`); no-op when the lock is
/// poisoned, there is no text page, or the bar is closed.
pub(super) fn note(edit: FindEdit) {
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(find) = media
            .as_mut()
            .and_then(|media| media.text_state.as_mut())
            .map(|state| &mut state.find)
        {
            // Only an open bar accepts edits: `src/ui/preview_window/window_proc.rs` routes keys to
            // the page once `is_open()` is false, so an edit reaching here after close is dropped.
            if find.open {
                find.pending.push(edit);
            }
        }
    }
}

/// Polled `Ctrl`+`F` request for the pin, true once per chord: the bar's key, the way `Ctrl`+`A` is
/// Select All's (`text_selection::pinned_select_all_requested`).
///
/// CONTRACT: requires `pin_is_focused() && text_selection::has_text_document()`; chord = `Ctrl` down
/// and (`F` press bit set, or `F` down now while `CHORD_HELD` was false — `swap`). WHY polled: a pin
/// is never sent shortcut keystrokes (`Ctrl`+`A`/`Ctrl`+`C` poll too), and `pin_is_focused` keeps a
/// chord pressed in another window from opening a bar in a pin behind it.
/// GOTCHA: the `F` press bit alone races — `src/shell/explorer_hook/input.rs::navigation_input`
/// reads every letter's press bit (via `type_ahead_keys`) on ticks with neither `Ctrl` nor `Alt`
/// down, so a quick `Ctrl`+`F` whose `Ctrl` is released first can lose the bit; the now-down edge
/// through `CHORD_HELD` catches a held chord.
/// ORDER: the `F` state is read only while `Ctrl` is down, so a read that finds the modifier gone
/// cannot spend the press bit; `CHORD_HELD` is stored `false` when `Ctrl` is up.
pub(super) fn pinned_find_requested() -> bool {
    if !pin_is_focused() || !text_selection::has_text_document() {
        return false;
    }

    unsafe {
        let control = GetAsyncKeyState(VK_CONTROL.0 as i32) as u16 & 0x8000 != 0;
        if !control {
            CHORD_HELD.store(false, Ordering::Relaxed);
            return false;
        }

        // One `GetAsyncKeyState(VK_F)` read gives both the press bit (`0x0001`) and the down bit (`0x8000`).
        // Read only under `Ctrl`: reading spends the press bit, and a pass that finds the modifier already
        // up must not consume a chord's press.
        let f = GetAsyncKeyState(VK_F.0 as i32) as u16;
        let held = f & 0x8000 != 0;
        let was_held = CHORD_HELD.swap(held, Ordering::Relaxed);

        f & 0x0001 != 0 || (held && !was_held)
    }
}

/// `F`-down state seen by the last poll while `Ctrl` was held (cleared when `Ctrl` is up): the half
/// of the chord no other reader can spend (`pinned_find_requested`). Relaxed is enough: tick/tests
/// only.
static CHORD_HELD: AtomicBool = AtomicBool::new(false);

/// `WM_CHAR` code unit -> `Some(char)` for a printable BMP character, else `None`.
/// CONTRACT: `wparam` is one UTF-16 code unit; surrogates fail `char::from_u32` (BMP-only field) and
/// control characters are dropped so keys already answered in `key_edit_with` (Backspace, Return,
/// `Ctrl` chords) are not applied twice — `TranslateMessage` emits a `WM_CHAR` for those too.
pub(super) fn typed_character(wparam: usize) -> Option<char> {
    char::from_u32(wparam as u32).filter(|character| !character.is_control())
}

/// Modifier keys a key arrived under, passed in by the caller instead of polled here so tests can
/// ask `Ctrl`+`←` without holding `Ctrl`.
///
/// GOTCHA: `WM_KEYDOWN` carries no modifiers; they are polled in the window procedure message road
/// (`key_edit` -> `Modifiers::polled`), not in the `WH_KEYBOARD_LL` hook, which must stay atomics
/// and short Win32 calls because every desktop keystroke waits on it
/// (`src/shell/key_input.rs::key_hook_proc`). Same polling rule as `Ctrl`+`A` and `Shift`+click
/// (`text_selection::shift_is_down`, `text_selection::control_is_down`).
#[derive(Clone, Copy, Default, Debug)]
pub(super) struct Modifiers {
    pub(super) shift: bool,
    pub(super) control: bool,
}

impl Modifiers {
    /// Current `Shift`/`Ctrl` state from `text_selection::shift_is_down` and
    /// `text_selection::control_is_down` (`GetAsyncKeyState` down bits).
    pub(super) fn polled() -> Self {
        Self {
            shift: text_selection::shift_is_down(),
            control: text_selection::control_is_down(),
        }
    }
}

/// Window's entry for one key pressed on the pin while the bar is up: reads `Modifiers::polled` and
/// maps `vk` through `key_edit_with`; `None` = a key the bar only swallows
/// (`src/ui/preview_window/window_proc.rs` queues `Some(edit)` and swallows every key while open).
/// CONTRACT: keys that type characters are not here — they arrive as `WM_CHAR` after
/// `TranslateMessage` (`typed_character`); a `Ctrl` chord arrives as both key and control character
/// and is handled here so `typed_character` drops the duplicate.
/// WHY `Ctrl`+`U` unmapped: browser view-source clears a line and Office underlines on it; clearing
/// the query is `Esc`'s (`FindEdit::ClearOrClose`, not `FindEdit::Close`).
pub(super) fn key_edit(vk: i32) -> Option<FindEdit> {
    key_edit_with(vk, Modifiers::polled())
}

/// Map one `vk` + `Modifiers` to the find-bar `FindEdit`; `None` = swallow only.
///
/// Table:
/// - `Esc` -> `ClearOrClose`; `Enter`/`F3` -> `Step(+1)`, with `Shift` -> `Step(-1)`; `↑`/`↓` ->
///   `History(-1)`/`History(1)`.
/// - `Ctrl` held: `A` `SelectAll`, `C` `Copy`, `X` `Cut`, `V` `Paste`, `Z` `Undo` (`Shift` ->
///   `Redo`), `Y` `Redo`, `←`/`→` `WordLeft`/`WordRight`, `Home`/`End` `Home`/`End`,
///   `Backspace`/`Delete` `DeleteWordLeft`/`DeleteWordRight`; all `Move` arms carry `shift`.
/// - Otherwise: `←`/`→` `CharacterLeft`/`CharacterRight`, `Home`/`End` `Home`/`End` (`shift`
///   extends), `Backspace` `Backspace`, `Delete` `DeleteForward`.
/// - Anything else (letters, `Space`, `Tab`, PgUp/PgDn) -> `None`;
///   `src/ui/preview_window/window_proc.rs` still swallows it.
///
/// ORDER: `Esc`/`Enter`/`F3`/`↑`/`↓` are matched before `Ctrl`, so `Ctrl` never changes them.
///
/// GOTCHA: the only key table for the bar, but
/// `src/ui/preview_window/pin_playlist.rs::key_while_the_search_has_focus` reuses it for the band's
/// search field. A message is the only road
/// while the bar is up: the hook stands down via `crate::app::seam::publish_find_bar_up` ->
/// `src/shell/key_input.rs::the_pin_answers_key` (`PassedOn` for every key while a text field is
/// up). WHY: the former hook-command key table swallowed `Space`/`T` before `TranslateMessage` could
/// produce `WM_CHAR`.
/// WHY editor order: `↑`/`↓` are query history (not matches), `Enter`/`Shift`+`Enter` step matches
/// and `F3` repeats `Enter`; PgUp/PgDn do nothing (a find field's arrows belong to the field, not
/// the page's scroll table).
pub(super) fn key_edit_with(vk: i32, held: Modifiers) -> Option<FindEdit> {
    let Modifiers { shift, control } = held;

    if vk == VK_ESCAPE.0 as i32 {
        return Some(FindEdit::ClearOrClose);
    }

    if vk == VK_RETURN.0 as i32 {
        return Some(FindEdit::Step(if shift { -1 } else { 1 }));
    }

    // `F3` repeats `Enter`; `Shift` makes it the step back.
    // `↑`/`↓` are the field's own query history, answered with or without `Ctrl` (a resting modifier is
    // not another chord; see `step_the_history`).
    if vk == VK_F3.0 as i32 {
        return Some(FindEdit::Step(if shift { -1 } else { 1 }));
    }

    if vk == VK_UP.0 as i32 {
        return Some(FindEdit::History(-1));
    }

    if vk == VK_DOWN.0 as i32 {
        return Some(FindEdit::History(1));
    }

    if control {
        return match vk {
            v if v == VK_A.0 as i32 => Some(FindEdit::SelectAll),
            v if v == VK_C.0 as i32 => Some(FindEdit::Copy),
            v if v == VK_X.0 as i32 => Some(FindEdit::Cut),
            v if v == VK_V.0 as i32 => Some(FindEdit::Paste),
            // `Ctrl`+`Z` undo; `Ctrl`+`Y` and `Ctrl`+`Shift`+`Z` redo — the Windows text-field pair.
            v if v == VK_Z.0 as i32 => Some(if shift {
                FindEdit::Redo
            } else {
                FindEdit::Undo
            }),
            v if v == VK_Y.0 as i32 => Some(FindEdit::Redo),
            v if v == VK_LEFT.0 as i32 => {
                Some(FindEdit::Move(text_find_field::Motion::WordLeft, shift))
            }
            v if v == VK_RIGHT.0 as i32 => {
                Some(FindEdit::Move(text_find_field::Motion::WordRight, shift))
            }
            v if v == VK_HOME.0 as i32 => {
                Some(FindEdit::Move(text_find_field::Motion::Home, shift))
            }
            v if v == VK_END.0 as i32 => Some(FindEdit::Move(text_find_field::Motion::End, shift)),
            v if v == VK_BACK.0 as i32 => Some(FindEdit::DeleteWordLeft),
            v if v == VK_DELETE.0 as i32 => Some(FindEdit::DeleteWordRight),
            _ => None,
        };
    }

    match vk {
        v if v == VK_BACK.0 as i32 => Some(FindEdit::Backspace),
        v if v == VK_DELETE.0 as i32 => Some(FindEdit::DeleteForward),
        v if v == VK_LEFT.0 as i32 => Some(FindEdit::Move(
            text_find_field::Motion::CharacterLeft,
            shift,
        )),
        v if v == VK_RIGHT.0 as i32 => Some(FindEdit::Move(
            text_find_field::Motion::CharacterRight,
            shift,
        )),
        v if v == VK_HOME.0 as i32 => Some(FindEdit::Move(text_find_field::Motion::Home, shift)),
        v if v == VK_END.0 as i32 => Some(FindEdit::Move(text_find_field::Motion::End, shift)),
        _ => None,
    }
}

/// One tick's drained `FindState::pending`, built by `take_settled`: field edits, switches, steps
/// and close are already applied; search and clipboard work run in `settle` after the page lock is
/// dropped, so edits arriving during a search queue for the next tick.
struct Settled {
    open: bool,
    closed: bool,
    search: bool,
    step: i32,
    path: PathBuf,
    options: TextPreviewOptions,
    query: String,
    case_sensitive: bool,
    whole_word: bool,
    /// Text to put on the clipboard in `settle` (a copy's selection or a cut's text), written
    /// directly through `text_selection::write_clipboard_text` (no `CURRENT_MEDIA` lock) outside the
    /// page lock. Only the `copy_page` road runs `text_selection::copy_text_preview`, whose
    /// `text_preview_clipboard_text` locks `CURRENT_MEDIA`; `std::sync::Mutex` is not reentrant.
    copy: Option<String>,
    /// `true` -> `settle` runs `text_selection::copy_text_preview` (page selection, or whole page when
    /// nothing is selected) instead of writing `copy`: set when `copy_target` picks `CopyTarget::Page`
    /// in the `FindEdit::Copy` arm of `take_settled`.
    copy_page: bool,
    /// `true` -> `settle` reads `text_selection::clipboard_text` outside the page lock, then calls
    /// `Field::paste` (which sanitizes), clears the history step and triggers a search.
    paste: bool,
}

/// Snapshot of everything the card draws: `open`, query text, caret/anchor, both switches, match
/// count and `current`. `PartialEq` gates repaint: a batch leaving this equal draws nothing (a band
/// repaint copies the whole page frame under the card; see `settle`). Caret blink is deliberately
/// absent — it is the tick's own question (`the_caret_turned`), not an edit's.
#[derive(PartialEq, Eq)]
struct Drawn {
    open: bool,
    query: String,
    caret: usize,
    anchor: usize,
    case_sensitive: bool,
    whole_word: bool,
    count: usize,
    current: Option<usize>,
}

/// Current `Drawn` snapshot from `CURRENT_MEDIA.text_state.find`, or `None` when media/text page is
/// absent or the lock is poisoned (see `Drawn`).
fn as_drawn() -> Option<Drawn> {
    let media = CURRENT_MEDIA.lock().ok()?;
    let find = &media.as_ref()?.text_state.as_ref()?.find;

    Some(Drawn {
        open: find.open,
        query: find.field.text().to_string(),
        caret: find.field.caret(),
        anchor: find.field.anchor(),
        case_sensitive: find.case_sensitive,
        whole_word: find.whole_word,
        count: find.matches.len(),
        current: find.current,
    })
}

/// Test counter: non-closed `settle` batches that owed a band paint (a search, or `Drawn` changed).
/// Closed-batch repaints (`settle` early return) and blink repaints (`the_caret_turned`) do not
/// increment. A count, not a flag, so a test compares one batch's delta (see `settle` and
/// `src/ui/preview_window/tests/text_find_bar.rs`).
pub(super) static BAR_PAINTS: AtomicU64 = AtomicU64::new(0);

/// Apply everything queued for the bar since the last tick and repaint only what changed.
///
/// ORDER:
/// 1. `step_the_hold` on this tick's clock (held-chevron repeats become `FindEdit::Step`).
/// 2. Snapshot `as_drawn()` (`before`); with no pending edits only `the_caret_turned` may repaint.
/// 3. `take_settled` drains `pending` and applies field/switch/step/close. Clipboard copy, page copy
///    and paste run outside the page lock; copy/cut/page copy happen before the closed early-return
///    so a cut survives the bar closing.
/// 4. Paste re-locks, writes the field, and sets `query`/`search` when text changed.
/// 5. Search runs `text_preview::find_all` with the lock dropped, then re-locks and returns without
///    writing if `state.path != settled.path` (file stepped while searching; `keep_text_place`).
///    A search sets `current = current_at_or_after(matches, state.first_line)`; `step != 0` applies
///    `stepped(current, step, total)`.
/// 6. Repaint gate: skip when `!settled.search && as_drawn() == before` (a no-op key draws nothing);
///    a search always paints so a just-opened bar (`0/0`) becomes visible. Increment `BAR_PAINTS`,
///    then `show_found_in_text_preview` for `current` (repaint if in view, scroll if off) or
///    `render_layered_preview` when there is no match to go to.
///
/// SAFETY: `hwnd` must be the preview window (or the pin window standing in it) on this thread;
/// passed to `OpenClipboard` and the repaint roads. Callers: tick
/// `src/ui/preview_window/event_loop.rs` and `src/ui/preview_window/pin_menu.rs` after Find.
pub(super) unsafe fn settle(hwnd: HWND) {
    // ORDER: repeats due on this tick's clock are queued before the batch's own edits are settled
    // (`step_the_hold`), so a repeat is one more `FindEdit::Step` in the same drain.
    step_the_hold(Instant::now());

    // Card state before the batch, compared with `as_drawn()` after search/step to gate the repaint
    // (see `Drawn`).
    let before = as_drawn();
    let Some(mut settled) = take_settled() else {
        // No edits queued: only the caret blink can have changed. An open bar advances its blink once per
        // `caret_blink()` and asks for a repaint on a phase flip; no open bar -> `false` (see
        // `the_caret_turned`).
        if the_caret_turned() {
            render_layered_preview(hwnd);
        }
        return;
    };

    // Copy/cut text is written before the closed early-return: a cut followed by `Esc` still reaches the
    // clipboard.
    if let Some(text) = settled.copy.take() {
        text_selection::write_clipboard_text(hwnd, &text);
    }
    if settled.copy_page {
        // Page copy takes the selected document text (or whole page when none selected) via
        // `copy_text_preview` — the same road `Ctrl`+`C` takes with no bar up.
        copy_text_preview(hwnd);
    }

    if settled.closed {
        // Close: the page stays put; highlights vanish because `take_settled` cleared `matches`/`current`
        // and `FindState::highlights` is `None` when closed.
        render_layered_preview(hwnd);
        return;
    }

    if !settled.open {
        return;
    }

    // Clipboard read/write happens here, outside the page lock and before the search, because a paste
    // changes the query the search reads.
    if settled.paste {
        if let Some(pasted) = text_selection::clipboard_text(hwnd) {
            if let Ok(mut media) = CURRENT_MEDIA.lock() {
                if let Some(find) = media
                    .as_mut()
                    .and_then(|media| media.text_state.as_mut())
                    .map(|state| &mut state.find)
                    .filter(|find| find.open)
                {
                    let before = find.field.text().to_string();
                    find.field.paste(&pasted);
                    if find.field.text() != before {
                        // Pasted text is the reader's own edit, not a history step: clear the history position and draft.
                        find.history_at = None;
                        find.history_draft = None;
                        find.blink.restart(Instant::now(), caret_blink());
                        settled.query = find.field.text().to_string();
                        settled.search = true;
                    }
                }
            }
        }
    }

    if settled.search {
        let matches = text_preview::find_all(
            &settled.path,
            settled.options,
            &settled.query,
            settled.case_sensitive,
            settled.whole_word,
        );

        let Ok(mut media) = CURRENT_MEDIA.lock() else {
            return;
        };
        let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) else {
            return;
        };
        if state.path != settled.path {
            return;
        }

        state.find.matches = matches;
        state.find.current = current_at_or_after(&state.find.matches, state.first_line);
    }

    if settled.step != 0 {
        if let Ok(mut media) = CURRENT_MEDIA.lock() {
            if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
                let current = state.find.current;
                let total = state.find.matches.len();
                state.find.current = stepped(current, settled.step, total);
            }
        }
    }

    // Repaint gate (`Drawn`): a batch that left the card identical owes no paint — e.g. `←` at query
    // start, `Shift`+`←` already at the end, `Backspace` at caret 0 — because a band repaint copies the
    // whole page frame under the card. Compared after search/step so a step landing on the match it
    // started from is skipped; blink is handled only in the no-edits path (`the_caret_turned`).
    // GOTCHA: a search is exempt — an opened bar whose kept query matches nothing has the same `Drawn`
    // as before the search (`0/0`, `current = None`) yet must paint, or it stays invisible until some
    // unrelated repaint.
    if !settled.search && as_drawn() == before {
        return;
    }

    BAR_PAINTS.fetch_add(1, Ordering::Relaxed);

    // Take the page to `current` via `show_found_in_text_preview`: in-view match -> repaint, off-view
    // -> scroll with lead lines; either way the frame carries the highlights.
    let at = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .and_then(|state| {
                state
                    .find
                    .current
                    .and_then(|current| state.find.matches.get(current))
                    .copied()
            })
    });

    let painted = at.is_some_and(|at| text_selection::show_found_in_text_preview(hwnd, at));
    if !painted {
        // No match to go to (`current == None`: empty query / no matches) or no page state: only the card
        // over the page changed -> plain repaint (`pin_chrome::paint_find_bar`).
        render_layered_preview(hwnd);
    }
}

/// Advance the open bar's `CaretBlink` by `caret_blink()` at `Instant::now()`; true iff the phase
/// flipped, i.e. the window owes a repaint.
/// CONTRACT: `false` when there is no media/text page, the lock is poisoned, or the bar is closed;
/// `CaretBlink::advance` toggles only when `now >= due` (at most one flip per tick).
/// ORDER: called from `settle` only when no edits were queued, so an edit's solid restart is not
/// overwritten by a blink in the same tick.
fn the_caret_turned() -> bool {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return false;
    };
    let Some(find) = media
        .as_mut()
        .and_then(|media| media.text_state.as_mut())
        .map(|state| &mut state.find)
        .filter(|find| find.open)
    else {
        return false;
    };

    find.blink.advance(Instant::now(), caret_blink())
}

/// Result of `copy_target`: which surface's text a `Ctrl`+`C` under the bar copies.
#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) enum CopyTarget {
    /// The query's selected text (`Field::selected_text`), copied verbatim.
    Field(String),
    /// The page's selection copied through `text_selection::copy_text_preview` (same as `Ctrl`+`C` with
    /// no bar up; whole page when the page holds no non-empty selection).
    Page,
}

/// Surface a `Ctrl`+`C` under the bar copies from: whichever of field/page was focused last, if it
/// has selected text; otherwise fall back to the other one's selection.
///
/// Inputs: `focused` (`FindFocus`), `field_text` = `Field::selected_text()` (empty = no query
/// selection), `page_has_a_selection` = non-empty `state.selection`.
/// CONTRACT:
/// - Field focused: empty `field_text` -> `Page`, else `Field(field_text)`.
/// - Page focused: no page selection -> `Field(field_text)`, else `Page`.
///
/// WHY: a bar being up (or a caret in the query) is not a claim on the clipboard — `FindFocus::Field`
/// is set by `open_text_find`/`press_the_field`, `FindFocus::Page` by a page press or drag
/// (`text_selection::begin_text_selection`, `text_selection::extend_text_selection`), so the last
/// surface the reader was in wins even when both have a selection.
pub(super) fn copy_target(
    focused: FindFocus,
    field_text: String,
    page_has_a_selection: bool,
) -> CopyTarget {
    match focused {
        FindFocus::Field if field_text.is_empty() => CopyTarget::Page,
        FindFocus::Field => CopyTarget::Field(field_text),
        FindFocus::Page if !page_has_a_selection => CopyTarget::Field(field_text),
        FindFocus::Page => CopyTarget::Page,
    }
}

/// Test seam: drain `pending` via `take_settled` without touching the clipboard; returns
/// `(settled.copy, settled.copy_page)`, or `None` when nothing was queued.
/// WHY: tests of which surface a `Ctrl`+`C` copies must not write the real clipboard; the decision
/// is `take_settled`'s (`FindEdit::Copy` arm -> `copy_target`).
#[cfg(test)]
pub(super) fn the_copy_a_batch_decided_for_a_test() -> Option<(Option<String>, bool)> {
    let settled = take_settled()?;
    Some((settled.copy, settled.copy_page))
}

/// Drain `FindState::pending` into a `Settled` batch, applying everything that needs no document:
/// field edits/selection/undo stack, switches, step count, history steps and close. Copy text, page
/// copy and paste are only recorded for `settle` to run outside the lock. `None` when the lock/page
/// is unavailable or `pending` is empty.
fn take_settled() -> Option<Settled> {
    let mut media = CURRENT_MEDIA.lock().ok()?;
    let state = media.as_mut()?.text_state.as_mut()?;
    // Read before `state.find` is borrowed mutably: `copy_target` needs both surfaces' selections.
    let page_has_a_selection = state
        .selection
        .is_some_and(|selection| !selection.is_empty());
    let find = &mut state.find;

    if find.pending.is_empty() {
        return None;
    }

    let mut settled = Settled {
        open: find.open,
        closed: false,
        search: false,
        step: 0,
        path: state.path.clone(),
        options: state.options,
        query: String::new(),
        case_sensitive: false,
        whole_word: false,
        copy: None,
        copy_page: false,
        paste: false,
    };
    let before = find.field.text().to_string();
    let ends_before = (find.field.caret(), find.field.anchor());
    // Field text right after a `FindEdit::History` in this batch (`None` if none ran): separates a
    // reader's own edit after a history step from the step itself (see the `history_at` check below).
    let mut after_the_history: Option<String> = None;

    for edit in std::mem::take(&mut find.pending) {
        match edit {
            FindEdit::Typed(character) => find.field.insert(character),
            FindEdit::Backspace => find.field.backspace(),
            FindEdit::DeleteForward => find.field.delete(),
            FindEdit::DeleteWordLeft => find.field.delete_word_left(),
            FindEdit::DeleteWordRight => find.field.delete_word_right(),
            FindEdit::Move(motion, extend) => {
                find.field.move_caret(motion, extend);
            }
            FindEdit::SelectAll => find.field.select_all(),
            FindEdit::Copy => {
                // Last-focused surface takes the chord; falls back to the other surface when the focused one has no
                // selection (`copy_target`). An empty field selection yields no copy text.
                match copy_target(
                    find.focused,
                    find.field.selected_text(),
                    page_has_a_selection,
                ) {
                    CopyTarget::Field(text) => {
                        if !text.is_empty() {
                            settled.copy = Some(text);
                        }
                    }
                    CopyTarget::Page => settled.copy_page = true,
                }
            }
            FindEdit::Cut => {
                let text = find.field.cut();
                if !text.is_empty() {
                    settled.copy = Some(text);
                }
            }
            FindEdit::Paste => settled.paste = true,
            FindEdit::Undo => {
                find.field.undo();
            }
            FindEdit::Redo => {
                find.field.redo();
            }
            FindEdit::ToggleCase => {
                find.case_sensitive = !find.case_sensitive;
                settled.search = true;
            }
            FindEdit::ToggleWholeWord => {
                find.whole_word = !find.whole_word;
                settled.search = true;
            }
            FindEdit::SearchAgain => settled.search = true,
            FindEdit::Step(delta) => {
                settled.step += delta;
                // A step commits the query to the run's history (`remember_the_query`): `Enter`/`F3`
                // (`key_edit_with`), the two chevrons (`press`), and the page's Find Next / `F3` while the bar is
                // open (`text_selection::find_next_in_text_preview`) all queue this arm.
                remember_the_query(find.field.text());
            }
            FindEdit::History(delta) => {
                step_the_history(find, delta);
                after_the_history = Some(find.field.text().to_string());
            }
            FindEdit::ClearOrClose => {
                // `Esc`: a non-empty query is cleared and the bar stays up; an already empty query closes the bar —
                // one key does clear then close in sequence (`FindEdit::ClearOrClose`).
                if !find.field.text().is_empty() {
                    // An emptied query is a finished search: commit it to history, clear the field, and drop any history
                    // step/draft.
                    remember_the_query(find.field.text());
                    find.field.clear();
                    find.history_at = None;
                    find.history_draft = None;
                    continue;
                }

                find.open = false;
                find.matches.clear();
                find.current = None;
                find.pressed = None;
                find.hold = None;
                find.dragging = false;
                find.click_run = None;
                settled.closed = true;
                settled.open = false;
                break;
            }
            FindEdit::Close => {
                // Close (cross button): commit the query to the run's history so `↑`/`↓` can recall it
                // (`remember_the_query`).
                remember_the_query(find.field.text());
                find.open = false;
                find.matches.clear();
                find.current = None;
                // The bar is gone: drop pressed button, hold, drag and click run so nothing keeps stepping, drawing
                // or extending a selection (`take_the_press`, `release`); the page takes the pointer from here.
                find.pressed = None;
                find.hold = None;
                find.dragging = false;
                find.click_run = None;
                settled.closed = true;
                settled.open = false;
                // `break`: edits queued after a close in the same batch are dropped — keys after the bar is gone
                // belong to the page's roads in `src/ui/preview_window/window_proc.rs`.
                break;
            }
        }
    }

    // Any edit that changed field text or caret/anchor leaves the caret solid for a blink
    // (`CaretBlink::restart`). A no-op edit leaves blink untouched: a batch that draws nothing must not
    // light the caret while the screen still shows the old phase (see `settle`).
    if (find.field.caret(), find.field.anchor()) != ends_before || find.field.text() != before {
        find.blink.restart(Instant::now(), caret_blink());
    }

    // A reader's own edit over a history entry ends the history step (`↓` draft is gone); compare with
    // the text right after this batch's history step, not the text at batch start, so a character typed
    // after a step clears `history_at` while a step after typing keeps it (see `step_the_history`).
    if find.history_at.is_some() && after_the_history.as_deref() != Some(find.field.text()) {
        find.history_at = None;
        find.history_draft = None;
    }

    settled.query = find.field.text().to_string();
    // Any change to the query re-runs the search, however it was made (typing, deleting a selection,
    // undo, paste applied in `settle`); caret moves and select-all do not change the query.
    if settled.query != before {
        settled.search = true;
    }
    settled.case_sensitive = find.case_sensitive;
    settled.whole_word = find.whole_word;
    settled.open = find.open;

    Some(settled)
}

/// Index of the first match whose anchor line is `>= line` (`state.first_line`, the reader's line),
/// else 0 (wrap to top); `None` when `matches` is empty. UNIT: `Selection::anchor.0` is the document
/// line, `anchor.1` the char offset in that line.
fn current_at_or_after(matches: &[text_preview::Selection], line: usize) -> Option<usize> {
    if matches.is_empty() {
        return None;
    }

    Some(
        matches
            .iter()
            .position(|found| found.anchor.0 >= line)
            .unwrap_or(0),
    )
}

/// Next `current` after a step of `delta` (±1) over `total` matches, wrapping modulo `total` at both
/// ends; `None` when `total == 0`; from `None` a negative step wraps to `total - 1`, a positive one
/// to `0`. `rem_euclid` keeps the wrap right for a multi-unit `delta` (accumulated steps).
fn stepped(current: Option<usize>, delta: i32, total: usize) -> Option<usize> {
    if total == 0 {
        return None;
    }

    Some(match current {
        Some(at) => (at as i64 + delta as i64).rem_euclid(total as i64) as usize,
        None if delta < 0 => total - 1,
        None => 0,
    })
}
