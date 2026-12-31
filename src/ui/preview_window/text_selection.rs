//! Selection, clipboard, `Ctrl`+`C`/`Ctrl`+`A` polling and Find Next for a text preview page.
//!
//! CONTRACT: page selection state is `TextPreviewState` under `CURRENT_MEDIA`, built only when
//! `options.full_mode` (`src/ui/preview_window/load.rs::painted_text_media`); production sets
//! `full_mode = pinned()` (`src/ui/preview_window/media_data.rs::current_text_options`), so a hover
//! text page has no `text_state` and never starts a selection. Presses and drags arrive from
//! `src/ui/preview_window/window_proc.rs`; the selection is painted into the frame by
//! `src/ui/preview_window/pointer.rs::repaint_text_preview`.

use super::*;

/// Starts a selection at frame point `(x, y)` and advances the click ladder.
///
/// CONTRACT: `false` when `CURRENT_MEDIA` is poisoned, media has no `text_state`, or
/// `state.lines` is empty; `window_proc` takes `true` as "the press belonged to a text page"
/// (takes capture and repaints). `true` sets `selecting` per the ladder and rewrites `selection`.
/// UNIT: `(x, y)` in frame coordinates (`window_proc` passes `media_point`).
pub(super) fn begin_text_selection(x: i32, y: i32) -> bool {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return false;
    };

    let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) else {
        return false;
    };
    if state.lines.is_empty() {
        return false;
    }

    // ORDER: click ladder per `within_double_click` (`src/ui/preview_window/pin_input.rs`):
    // press 1 = caret, press 2 = word under the pointer, press 3+ = whole line (`line_in`).
    // `click_run` saturates (`saturating_add`) so continued pressing stays on the line; a press
    // outside the double-click time/box restarts the run at 1.
    // CONTRACT: a plain press sets an empty selection at the point (which clears the old one);
    // Shift+press keeps the existing `selection.anchor` and moves the caret end
    // (`anchor_for_press`).
    let now = Instant::now();
    let run = state
        .click_run
        .filter(|(then, at, _)| within_double_click(*then, *at, now, (x, y)))
        .map_or(1, |(_, _, presses)| presses.saturating_add(1));
    state.click_run = Some((now, (x, y), run));
    state.drag_pointer = Some((x, y));

    // CONTRACT: `FindFocus::Page` even with a find bar up, so `Ctrl`+`C` copies the page selection
    // (`src/ui/preview_window/text_find.rs::copy_target`); a press in the query
    // (`text_find::press_the_field`) sets `FindFocus::Field` back.
    state.find.focused = FindFocus::Page;
    // INVARIANT: this press is the only place `focused` becomes true; only
    // `src/ui/preview_window/text_caret.rs::unfocus_page` (caption-band press) clears it. Focus
    // gates caret drawing and caret keys (`text_caret::page_has_focus`).
    state.focused = true;

    // CONTRACT: press 2 stores the word it took in `word_drag` for the following drag; press 1
    // and press 3+ leave it `None`. With `word_drag` set, a drag grows by whole character runs
    // (`src/text/text_preview/frame.rs::extend_word_selection`) and leaves the word whole while
    // the hand stays inside it; without it, a drag moves the caret end by characters.
    let word = (run == 2).then(|| text_preview::word_in(&state.lines, x, y));

    let at = text_preview::position_in(&state.lines, x, y);
    state.selection = Some(match (run, word) {
        // Press 3+ takes the whole line under the pointer (`line_in`: anchor `(line, 0)`, caret
        // `(line + 1, 0)`).
        (3.., _) => text_preview::line_in(&state.lines, y),
        (_, Some(word)) => word,
        (_, None) => text_preview::Selection {
            anchor: anchor_for_press(state.selection, shift_is_down(), at),
            caret: at,
        },
    });
    // ORDER: the press also sets `caret = selection.caret`, clears the vertical-move goal
    // (`caret_goal = None`) and restarts the blink solid at `now`, while the `CURRENT_MEDIA` guard
    // is held. GOTCHA: do not call a `text_caret` helper here — it would re-lock `CURRENT_MEDIA`,
    // which this thread already holds (`src/ui/preview_window/text_caret.rs`).
    if let Some(selection) = state.selection {
        state.caret = Some(selection.caret);
        state.caret_goal = None;
        state.caret_blink.restart(now, text_find::caret_blink());
    }
    state.word_drag = word;
    // CONTRACT: only presses 1 and 2 arm a drag (`run < 3`); press 3+ takes a whole line and must
    // not arm one, or the first move would grow from the caret/`word_drag` and cut the line back.
    state.selecting = run < 3;
    true
}

/// Anchor for a press: the pressed point, or with `shift` the existing selection's `anchor` so a
/// Shift+click grows the range from its far end. Falls back to `at` when nothing is selected.
pub(super) fn anchor_for_press(
    selection: Option<text_preview::Selection>,
    shift: bool,
    at: (usize, usize),
) -> (usize, usize) {
    match selection {
        Some(selection) if shift => selection.anchor,
        _ => at,
    }
}

/// Whether either Shift is down now (`GetAsyncKeyState` high bit).
///
/// WHY polled: `WM_KEYDOWN` carries no modifier state, and a preview that does not take focus is
/// sent no keystroke at all; callers ask at press/message time instead. Callers:
/// `begin_text_selection`, `text_find::Modifiers::polled` (`src/ui/preview_window/text_find.rs`).
pub(super) fn shift_is_down() -> bool {
    unsafe { GetAsyncKeyState(VK_SHIFT.0 as i32) as u16 & 0x8000 != 0 }
}

/// Whether either Ctrl is down now (`GetAsyncKeyState` high bit); polled for the same reason as
/// `shift_is_down`.
///
/// Callers: `text_find::Modifiers::polled` (`src/ui/preview_window/text_find.rs::key_edit` reads
/// `Ctrl` with `A/C/X/V/Z/Y`, `Ctrl`+arrows, `Ctrl`+Home/End and `Ctrl`+Backspace/Delete), the
/// playlist-search `Ctrl`+`F` press and the `Ctrl` right-click gate in
/// `src/ui/preview_window/window_proc.rs`, and the hover copy chords in this file.
pub(super) fn control_is_down() -> bool {
    unsafe { GetAsyncKeyState(VK_CONTROL.0 as i32) as u16 & 0x8000 != 0 }
}

/// Moves the selection's caret end to frame point `(x, y)` during a drag.
///
/// CONTRACT: `None` = lock poisoned or no `text_state`; `Some(false)` = no drag armed
/// (`!state.selecting`) or selection unchanged; `Some(true)` = selection changed (the only case
/// `window_proc` and `src/ui/preview_window/pointer.rs::step_text_drag_selection` repaint on).
/// While selecting, `drag_pointer` is recorded even when the selection did not change, so
/// `src/ui/preview_window/pointer.rs::text_drag_step` can follow a drag past the frame edge.
pub(super) fn extend_text_selection(x: i32, y: i32) -> Option<bool> {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return None;
    };

    let state = media.as_mut()?.text_state.as_mut()?;
    if !state.selecting {
        return Some(false);
    }

    // CONTRACT: a drag in the page keeps `FindFocus::Page` (same reason as the press that began
    // it, `begin_text_selection`).
    state.find.focused = FindFocus::Page;

    // INVARIANT: `drag_pointer` is updated on every drag move even when the selection did not
    // change; `src/ui/preview_window/pointer.rs::text_drag_step` reads it from the tick to scroll a
    // drag held past the frame edge.
    state.drag_pointer = Some((x, y));

    let at = text_preview::position_in(&state.lines, x, y);
    // CONTRACT: with `word_drag` set the drag grows by whole runs from that word
    // (`src/text/text_preview/frame.rs::extend_word_selection`); otherwise it keeps the current
    // anchor (or `at` when none) and moves the caret end to `at`.
    let grown = match state.word_drag {
        Some(word) => text_preview::extend_word_selection(&state.lines, word, x, y),
        None => text_preview::Selection {
            anchor: state.selection.map_or(at, |selection| selection.anchor),
            caret: at,
        },
    };
    let changed = state.selection != Some(grown);

    if changed {
        state.selection = Some(grown);
    }

    Some(changed)
}

/// Ends a selection drag: clears `drag_pointer` and `word_drag` and returns whether a drag was
/// armed (`selecting` was true; `window_proc` releases capture on `true`). `false` on poisoned
/// lock or no `text_state`.
pub(super) fn end_text_selection() -> bool {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return false;
    };

    media
        .as_mut()
        .and_then(|media| media.text_state.as_mut())
        .map(|state| {
            state.drag_pointer = None;
            // INVARIANT: `word_drag` dies with the drag it belongs to; the next drag grows by
            // characters unless its own press takes a new word (`begin_text_selection`).
            state.word_drag = None;
            std::mem::replace(&mut state.selecting, false)
        })
        .unwrap_or(false)
}

/// Whether the on-screen text page has a non-empty selection (`Selection::is_empty` is
/// `anchor == caret`). Gate for `text_preview_copy_requested`; `false` on poisoned lock or no
/// `text_state`.
pub(super) fn has_text_selection() -> bool {
    CURRENT_MEDIA
        .lock()
        .map(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .and_then(|state| state.selection)
                .map(|selection| !selection.is_empty())
                .unwrap_or(false)
        })
        .unwrap_or(false)
}

/// Selects the whole document (`anchor = (0, 0)`, `caret = (usize::MAX, usize::MAX)`) and
/// repaints.
///
/// CONTRACT: no-op with no `text_state` or empty `lines`. The frame paints only the visible part;
/// the selection and a Copy reach the whole document (`src/text/text_preview/document.rs::text_of`
/// clamps the sentinel end to the last line).
/// SAFETY: `hwnd` must be a live preview window handle for `repaint_text_preview`.
pub(super) unsafe fn select_all_text_preview(hwnd: HWND) {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return;
    };

    let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) else {
        return;
    };
    if state.lines.is_empty() {
        return;
    }

    state.selection = Some(text_preview::Selection {
        anchor: (0, 0),
        caret: (usize::MAX, usize::MAX),
    });

    // ORDER: drop the `CURRENT_MEDIA` guard before `repaint_text_preview`, which locks it.
    drop(media);

    repaint_text_preview(hwnd);
}

/// Text a Copy takes from the on-screen text page: the non-empty selection, or the whole document
/// when nothing (or an empty selection) is selected. `None` on poisoned lock, no `text_state`, or
/// no drawn lines (`text_of` returns `None`).
pub(super) fn text_preview_clipboard_text() -> Option<String> {
    let (path, options, selection) = CURRENT_MEDIA.lock().ok().and_then(|media| {
        let media = media.as_ref()?;
        let state = media.text_state.as_ref()?;

        Some((state.path.clone(), state.options, state.selection))
    })?;

    // CONTRACT: an empty/absent selection expands to the whole-document sentinel, matching
    // `select_all_text_preview`; `copy_text_preview` refuses `None`/empty results.
    let selection = selection
        .filter(|selection| !selection.is_empty())
        .unwrap_or(text_preview::Selection {
            anchor: (0, 0),
            caret: (usize::MAX, usize::MAX),
        });

    text_preview::text_of(&path, options, selection)
}

/// Copies the page's selection (or whole document, `text_preview_clipboard_text`) to the
/// clipboard through `write_clipboard_text`; `false` when there is no non-empty text or the write
/// failed (`OpenClipboard`/`GlobalAlloc`/`SetClipboardData`).
/// SAFETY: `hwnd` must be the preview or pinned window handle passed to `OpenClipboard`.
pub(super) unsafe fn copy_text_preview(hwnd: HWND) -> bool {
    let Some(text) = text_preview_clipboard_text().filter(|text| !text.is_empty()) else {
        return false;
    };

    write_clipboard_text(hwnd, &text)
}

/// Writes `text` as `CF_UNICODETEXT` (UTF-16, NUL-terminated) to the clipboard; `true` iff
/// `SetClipboardData` took the block.
///
/// CONTRACT: the only clipboard write path in the app (`SetClipboardData` appears nowhere else
/// under `src/`). Callers: `copy_text_preview`, `text_find::settle` (query copy/cut),
/// `src/ui/preview_window/pin_menu.rs` (copy rows),
/// `src/ui/preview_window/pin_info_panel.rs::copy_selection`.
/// INVARIANT: the clipboard owns the `GMEM_MOVEABLE` block once `SetClipboardData` succeeds; only
/// the `GlobalLock`-failed and `SetClipboardData`-failed paths call `GlobalFree`; `CloseClipboard`
/// runs on every exit.
/// GOTCHA: `EmptyClipboard` runs before the allocation, so a failure after it leaves the clipboard
/// empty rather than holding the previous contents; only an `OpenClipboard` failure leaves them
/// untouched.
/// SAFETY: `hwnd` must be a window handle (or null) accepted by `OpenClipboard`.
pub(super) unsafe fn write_clipboard_text(hwnd: HWND, text: &str) -> bool {
    if OpenClipboard(hwnd).is_err() {
        return false;
    }

    let _ = EmptyClipboard();

    let units: Vec<u16> = text.encode_utf16().chain(std::iter::once(0)).collect();
    let mut copied = false;

    if let Ok(block) = GlobalAlloc(GMEM_MOVEABLE, units.len() * std::mem::size_of::<u16>()) {
        let target = GlobalLock(block) as *mut u16;
        if target.is_null() {
            let _ = GlobalFree(block);
        } else {
            std::ptr::copy_nonoverlapping(units.as_ptr(), target, units.len());
            let _ = GlobalUnlock(block);

            if SetClipboardData(CF_UNICODETEXT.0 as u32, HANDLE(block.0)).is_err() {
                let _ = GlobalFree(block);
            } else {
                // The clipboard owns the block now.
                copied = true;
            }
        }
    }

    let _ = CloseClipboard();
    copied
}

/// Reads `CF_UNICODETEXT` from the clipboard as-is (multi-line text, BOM included); `None` when
/// the format is absent, `OpenClipboard`/`GetClipboardData` fails, or the UTF-16 is invalid.
///
/// CONTRACT: callers sanitize before a query sees it — `text_find_field::sanitize_pasted`
/// (`src/ui/preview_window/text_find_field.rs`: one line, collapsed spaces, BOM/controls dropped,
/// `QUERY_LIMIT`). Callers: `text_find::settle` paste, `src/ui/preview_window/pin_playlist.rs`
/// playlist-search paste.
/// GOTCHA: the `GetClipboardData` handle belongs to the clipboard (lock/unlock, never free);
/// `GlobalUnlock` runs only when the lock succeeded; `CloseClipboard` always runs.
/// WHY untested: a test would only exercise a mocked clipboard; kept minimal instead.
/// SAFETY: `hwnd` must be a window handle (or null) accepted by `OpenClipboard`.
pub(super) unsafe fn clipboard_text(hwnd: HWND) -> Option<String> {
    if IsClipboardFormatAvailable(CF_UNICODETEXT.0 as u32).is_err() || OpenClipboard(hwnd).is_err()
    {
        return None;
    }

    let mut text = None;
    if let Ok(block) = GetClipboardData(CF_UNICODETEXT.0 as u32) {
        let block = HGLOBAL(block.0);
        let units = GlobalLock(block) as *const u16;
        if !units.is_null() {
            let mut length = 0usize;
            while *units.add(length) != 0 {
                length += 1;
            }
            text = String::from_utf16(std::slice::from_raw_parts(units, length)).ok();
            let _ = GlobalUnlock(block);
        }
    }

    let _ = CloseClipboard();
    text
}

/// Whether `Ctrl`+`C` was just pressed over a text preview with a non-empty selection.
///
/// ORDER: refuse if `text_find::is_open()`, if `has_text_selection()` is false, or if `pinned()`
/// and `!pin_is_focused()`; only then poll `GetAsyncKeyState`: high bit of `VK_CONTROL` (down) and
/// low bit of `VK_C` (pressed since the last poll; this read consumes it).
/// WHY polled: the preview never takes focus, so no key message arrives; a chord read from the
/// keyboard could belong to whatever window is in front, hence the `pin_is_focused` gate
/// (`src/ui/preview_window/pin_model.rs::pin_is_focused`). Caller:
/// `src/ui/preview_window/event_loop.rs` -> `copy_text_preview` (after the Info Panel check).
/// XREF: `src/ui/preview_window/pin_info_panel.rs::copy_requested` polls the same bits.
pub(super) fn text_preview_copy_requested() -> bool {
    // CONTRACT: with the find bar up, `Ctrl`+`C` is the bar's (`text_find::key_edit_with` ->
    // `FindEdit::Copy` -> `copy_target`), never the page's.
    if text_find::is_open() {
        return false;
    }

    if !has_text_selection() {
        return false;
    }

    if pinned() && !pin_is_focused() {
        return false;
    }

    unsafe {
        let control = GetAsyncKeyState(VK_CONTROL.0 as i32) as u16 & 0x8000 != 0;
        let just_pressed = GetAsyncKeyState(VK_C.0 as i32) & 1 != 0;
        control && just_pressed
    }
}

/// Whether `Ctrl`+`A` was just pressed over a focused pinned text page.
///
/// ORDER: refuse if `text_find::is_open()`, `!pin_is_focused()` (implies `pinned()`), or
/// `!has_text_document()`; only then poll `VK_CONTROL` high bit and `VK_A` low bit (just-pressed,
/// consumed by the read). Same polling rationale as `text_preview_copy_requested`; the
/// `pin_is_focused` gate keeps a chord pressed in another window from selecting all in a pin
/// behind it (`src/ui/preview_window/pin_model.rs::pin_is_focused`). Caller:
/// `src/ui/preview_window/event_loop.rs` -> `select_all_text_preview`.
/// WHY pinned only: `full_mode` (and therefore `text_state`) exists only on a pin
/// (`src/ui/preview_window/media_data.rs::current_text_options`); a hover is read-only.
pub(super) fn pinned_select_all_requested() -> bool {
    // CONTRACT: with the find bar up, `Ctrl`+`A` is the query's (`FindEdit::SelectAll` in
    // `src/ui/preview_window/text_find.rs::key_edit_with`).
    if text_find::is_open() {
        return false;
    }

    if !pin_is_focused() || !has_text_document() {
        return false;
    }

    unsafe {
        let control = GetAsyncKeyState(VK_CONTROL.0 as i32) as u16 & 0x8000 != 0;
        let just_pressed = GetAsyncKeyState(VK_A.0 as i32) & 1 != 0;
        control && just_pressed
    }
}

/// Whether the on-screen media carries a `TextPreviewState` (a full-mode text page; pinned only
/// in production, `src/ui/preview_window/load.rs::painted_text_media`). Does not require
/// non-empty `lines`; `false` on poisoned lock or no media.
/// Callers: `pinned_select_all_requested`, `text_find::pinned_find_requested`.
pub(super) fn has_text_document() -> bool {
    CURRENT_MEDIA
        .lock()
        .map(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .is_some()
        })
        .unwrap_or(false)
}

/// Command IDs returned by `TrackPopupMenu` in `show_text_preview_menu` (`TPM_RETURNCMD`);
/// private to that menu, not `WM_COMMAND` IDs.
pub(super) const ID_TEXT_PREVIEW_SELECT_ALL: usize = 1;
pub(super) const ID_TEXT_PREVIEW_COPY: usize = 2;

/// Document lines kept above a found occurrence when the page scrolls to it, so the match lands
/// below the top edge rather than on it. `show_found_in_text_preview` clamps it to
/// `visible_lines - 1` for a short box; the resulting first line is capped at `max_first_line()`.
const FIND_LEAD_LINES: usize = 2;

/// Finds the next occurrence of the page's own selection and selects it: `F3` and the pin menu's
/// `Find Next` row are the same command (`src/ui/preview_window/pin_geometry.rs` `PinCommand::FindNext`,
/// `src/ui/preview_window/pin_menu.rs` `TextMenuRow::FindNext`).
///
/// CONTRACT: with the find bar open, queues `FindEdit::Step(1)` and returns without touching the
/// page's selection (`text_find::settle` steps the query's matches). Otherwise: no selection or an
/// empty one -> no-op; `text_preview::find_next` (`src/text/text_preview/document.rs`) wraps around
/// the document, case-sensitive, needle from the selection's first line, and returns `None` when
/// there is no other occurrence -> no-op. On a hit, `state.selection = Some(found)` is written
/// before `show_found_in_text_preview` repaints or scrolls.
/// SAFETY: `hwnd` must be a live preview window handle for `show_found_in_text_preview`.
pub(super) unsafe fn find_next_in_text_preview(hwnd: HWND) {
    // CONTRACT: find bar open -> the bar's step, page selection untouched
    // (`src/ui/preview_window/text_find.rs::settle` handles `FindEdit::Step`).
    if text_find::is_open() {
        text_find::note(FindEdit::Step(1));
        return;
    }

    let Some((path, options, selection)) = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media.as_ref().and_then(|media| {
            media
                .text_state
                .as_ref()
                .map(|state| (state.path.clone(), state.options, state.selection))
        })
    }) else {
        return;
    };

    let Some(selection) = selection.filter(|selection| !selection.is_empty()) else {
        return;
    };
    let Some(found) = text_preview::find_next(&path, options, selection) else {
        return;
    };

    // ORDER: write the selection before `show_found_in_text_preview`; its repaint/scroll renders
    // the state as it stands (`src/ui/preview_window/pointer.rs::scroll_text_preview`).
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.selection = Some(found);
        }
    }

    show_found_in_text_preview(hwnd, found);
}

/// Shows a found `Selection` on screen: repaints when its anchor line is already within
/// `first_line..first_line + visible_lines`, else scrolls so the line sits `FIND_LEAD_LINES` below
/// the top, clamped to `max_first_line()`.
///
/// CONTRACT: returns `true` when it painted or scrolled the page; `false` only when the lock is
/// poisoned or there is no `text_state` (nothing drawn). Callers: `find_next_in_text_preview` and
/// `text_find::settle` (`src/ui/preview_window/text_find.rs`), which repaints only the chrome card
/// when this returns `false`.
/// SAFETY: `hwnd` must be a live preview window handle for `repaint_text_preview` /
/// `scroll_text_preview`.
pub(super) unsafe fn show_found_in_text_preview(
    hwnd: HWND,
    found: text_preview::Selection,
) -> bool {
    let Some((first_line, visible, max_first_line)) = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media.as_ref().and_then(|media| {
            media.text_state.as_ref().map(|state| {
                (
                    state.first_line,
                    state.visible_lines,
                    state.max_first_line(),
                )
            })
        })
    }) else {
        return false;
    };

    if (first_line..first_line + visible).contains(&found.anchor.0) {
        repaint_text_preview(hwnd);
    } else {
        // Lead is clamped so a one-line box gets no lead and the target never goes before
        // `max_first_line()` (document end).
        let lead = FIND_LEAD_LINES.min(visible.saturating_sub(1));
        let line = found.anchor.0.saturating_sub(lead).min(max_first_line);
        scroll_text_preview(hwnd, line);
    }

    true
}

/// Shows the text preview's context menu (`Select All`, `Copy`) at client point `(x, y)` and runs
/// the chosen command.
///
/// CONTRACT: caller is `src/ui/preview_window/window_proc.rs` `WM_RBUTTONUP` when
/// `TEXT_PREVIEW_HOLDING && !pinned()` (pinned pages use `pin_menu`'s `Text` page instead).
/// `TPM_RETURNCMD | TPM_NONOTIFY` returns the command id directly (no message loop needed).
/// `SetForegroundWindow(hwnd)` runs first: Win32 dismisses a popup menu on the first click outside
/// unless its owner is foreground, and this preview never activates on its own.
/// UNIT: `(x, y)` client coordinates (`message_point`), converted to screen for `TrackPopupMenu`.
/// SAFETY: `hwnd` must be a live preview window handle for `ClientToScreen`/`TrackPopupMenu` and
/// the commands it runs.
pub(super) unsafe fn show_text_preview_menu(hwnd: HWND, x: i32, y: i32) {
    let Ok(menu) = CreatePopupMenu() else {
        return;
    };

    let _ = AppendMenuW(
        menu,
        MF_STRING,
        ID_TEXT_PREVIEW_SELECT_ALL,
        w!("Select All"),
    );
    let _ = AppendMenuW(menu, MF_STRING, ID_TEXT_PREVIEW_COPY, w!("Copy"));

    let mut point = POINT { x, y };
    let _ = ClientToScreen(hwnd, &mut point);

    // GOTCHA: `TrackPopupMenu` needs its owner in the foreground or the first click outside only
    // dismisses the menu; the layered preview is `WS_EX_NOACTIVATE`, so foreground is asked for
    // explicitly (no activation).
    let _ = SetForegroundWindow(hwnd);

    let command = TrackPopupMenu(
        menu,
        TPM_RETURNCMD | TPM_NONOTIFY | TPM_LEFTALIGN | TPM_TOPALIGN,
        point.x,
        point.y,
        0,
        hwnd,
        None,
    );

    let _ = DestroyMenu(menu);

    match command.0 as usize {
        ID_TEXT_PREVIEW_SELECT_ALL => select_all_text_preview(hwnd),
        ID_TEXT_PREVIEW_COPY => {
            copy_text_preview(hwnd);
        }
        _ => {}
    }
}
