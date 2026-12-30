//! Pointer snapshot (`PointerTick`) and place identity (`HoverLocation`) for one tick.
//!
//! WHY place facts are compared one field at a time, only where both looks answered them:
//! the facts are not equally reliable — the URL comes from the browser object without a walk,
//! while the folder is a shell-object walk to a filesystem path that can fail on a share, slow
//! disk or library. Compared as one formatted key ("first fact that answered"), repeated looks
//! at one place flipped between `folder:–` and `url:–`, taking the preview of an unmoved file
//! down and putting it back (see `hover_location_changed`).

use super::*;

/// Place facts from one look, one field per fact: open folder, search root, location URL, and
/// the view/frame window handle the place is compared by.
///
/// CONTRACT: fields are compared only where both looks answered them (see
/// `hover_location_changed`), so a fact one look failed to read does not read as a different
/// place.
#[derive(Clone, Default)]
pub(super) struct HoverLocation {
    pub(super) folder: Option<String>,
    pub(super) search_root: Option<String>,
    pub(super) location_url: Option<String>,
    pub(super) view_hwnd: Option<isize>,
}

impl HoverLocation {
    /// Place facts from one look's hints, each text fact normalized by `location_fact_key` so
    /// alternate Shell spellings of one place compare equal; `view_hwnd` is kept as-is.
    ///
    /// Stores the comparison form rather than the raw Shell string: the only use of a stored
    /// fact is comparison with the next look (see `hover_location_changed`).
    pub(super) fn of(hints: &HoverResolverHints) -> Self {
        Self {
            folder: hints.current_folder.as_deref().map(location_fact_key),
            search_root: hints.search_root.as_deref().map(location_fact_key),
            location_url: hints.location_url.as_deref().map(location_fact_key),
            view_hwnd: hints.shell_view_hwnd,
        }
    }

    /// Whether the look answered at least one of the four place facts.
    ///
    /// CONTRACT: a look that read none of them is not a place to compare against; it is a shell
    /// that said nothing, and nothing follows from it either way (see `click_place`).
    pub(super) fn was_answered(&self) -> bool {
        self.folder.is_some()
            || self.search_root.is_some()
            || self.location_url.is_some()
            || self.view_hwnd.is_some()
    }
}

/// Normalize one place fact so two spellings of one place compare equal.
///
/// ORDER: strip a verbatim prefix (`\\?\UNC\` -> `\\`, `\\?\` -> ``), trim trailing `\`/`/`
/// (keeping the original if trimming would empty it), then keep case for `search-ms:` URLs and
/// ASCII-lowercase everything else.
///
/// WHY: `src/shell/explorer_hook/locations.rs::normalize_existing_path` canonicalizes a folder
/// where it can (yielding the verbatim `\\?\...` form) and otherwise leaves the Shell spelling,
/// so one folder can answer the verbatim form on one look and the plain path on the next. Windows
/// treats case and trailing separators as the same path; a search query's case is the query, so
/// `search-ms:` URLs are not case-folded.
/// UNIT: UTF-8 `str`; case folding is ASCII-only (non-ASCII case is not folded).
pub(super) fn location_fact_key(fact: &str) -> String {
    let trimmed = fact.trim();
    let unverbatim = match trimmed.strip_prefix(r"\\?\UNC\") {
        Some(share) => format!(r"\\{share}"),
        None => trimmed.strip_prefix(r"\\?\").unwrap_or(trimmed).to_string(),
    };

    let unrooted = unverbatim.trim_end_matches(['\\', '/']);
    let unrooted = if unrooted.is_empty() {
        unverbatim.as_str()
    } else {
        unrooted
    };

    if is_search_ms_url(unrooted) {
        unrooted.to_string()
    } else {
        unrooted.to_ascii_lowercase()
    }
}

/// Whether two looks at the view describe different places.
///
/// CONTRACT: a fact differs only where both looks answered it (`Some` on both sides); `None` on
/// either side never counts as a change. Where both answered, a difference is a move: another
/// folder, another search, or another view/tab handle.
/// WHY: reading a missing answer as a different place is what blinked the preview (see
/// `HoverLocation`).
pub(super) fn hover_location_changed(previous: &HoverLocation, current: &HoverLocation) -> bool {
    /// Whether both looks answered one fact and disagree on it.
    fn differs<T: PartialEq>(previous: &Option<T>, current: &Option<T>) -> bool {
        match (previous.as_ref(), current.as_ref()) {
            (Some(previous), Some(current)) => previous != current,
            _ => false,
        }
    }

    differs(&previous.folder, &current.folder)
        || differs(&previous.search_root, &current.search_root)
        || differs(&previous.location_url, &current.location_url)
        || differs(&previous.view_hwnd, &current.view_hwnd)
}

/// Replace `slot` with `place` and return whether it differs from the previous baseline.
///
/// CONTRACT: an empty `slot` establishes the baseline and returns `false`. Callers treat a
/// changed place as a landing rather than a pick: keyboard focus landing
/// (`src/shell/explorer_hook/pin_watch.rs::note_place`) and listing selection
/// (`src/shell/explorer_hook/pin_watch.rs::note_selection`).
pub(super) fn take_place(slot: &mut Option<HoverLocation>, place: HoverLocation) -> bool {
    let moved = slot
        .as_ref()
        .is_some_and(|previous| hover_location_changed(previous, &place));
    *slot = Some(place);

    moved
}

/// Whether a raw `GetAsyncKeyState` result means the key/button is down or was just pressed.
/// UNIT: `state` is `GetAsyncKeyState(...) as u16`; tests bit 15 (down now, `0x8000`) and bit 0
/// (pressed since the previous call, `0x0001`).
pub(super) fn is_pressed_or_down_state(state: u16) -> bool {
    (state & 0x8000) != 0 || (state & 0x0001) != 0
}

/// One tick's pointer snapshot: position, display scale, and the window under the pointer.
///
/// INVARIANT: one reading of each per tick, not one per caller — every question a tick asks
/// about the pointer refers to the same instant (whether the hand moved, which window is under
/// it, which display scale applies). A fresh cursor read mid-tick asks about a later instant and
/// pays a syscall. The one deliberate fresh read is the preview loop's re-anchor before layout
/// (`src/ui/preview_window/media_types.rs::replay_where_the_pointer_is`), on the drawing thread.
#[derive(Clone, Copy)]
pub(super) struct PointerTick {
    pub(super) point: POINT,
    /// Display scale (DPI) of the monitor the pointer is on; move tolerance is scaled by it in
    /// `src/shell/explorer_hook/resolver.rs::KeyboardPointerPause::move_threshold_px`.
    /// UNIT: DPI (96 = 100%).
    pub(super) dpi: u32,
    /// Window under the pointer (leaf/deepest child at the point); what a frame's views are told
    /// apart by (see `ItemWindow`).
    ///
    /// GOTCHA: a tooltip over the row it describes is not this window. It comes from
    /// `src/shell/window_classes.rs::the_window_under_the_point`, which walks below
    /// `tooltips_class32` popups and descends to the leaf, so a pointer on a row's text with a
    /// tooltip up still names the listing; a pick there needs that window.
    pub(super) window: HWND,
}

impl PointerTick {
    /// Build the tick's snapshot from a cursor position already in hand.
    ///
    /// ORDER: DPI from `monitor_dpi_from_point(point)`, window from
    /// `src/shell/window_classes.rs::the_window_under_the_point(point)`. The only constructor of
    /// a `PointerTick` (see `read_pointer` for callers that still need `GetCursorPos`).
    pub(super) fn of(point: POINT) -> Self {
        Self {
            point,
            dpi: monitor_dpi_from_point(point.x, point.y),
            window: crate::shell::window_classes::the_window_under_the_point(point),
        }
    }
}

/// Read the cursor position (`GetCursorPos`) and build a `PointerTick`; `None` if the read
/// fails.
pub(super) fn read_pointer() -> Option<PointerTick> {
    let mut point = POINT::default();
    if unsafe { GetCursorPos(&mut point) }.is_err() {
        return None;
    }

    Some(PointerTick::of(point))
}
