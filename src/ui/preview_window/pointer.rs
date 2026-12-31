//! Pointer predicates and text-preview interaction: the pointer item box, hold regions, wheel
//! claim boxes, scroll/relayout/selection-drag/size steps and scrollbar drag.

use super::*;

use crate::app::seam::FONT_SIZE_CHOICES;

/// Publish `POINTER_ITEM_BOX`: the box the view draws the item under the pointer in, as the
/// hook's look measured it. Called before the file is resolved
/// (`src/shell/explorer_hook/shell_views.rs::resolve_file_under_cursor`); withdrawn by
/// `clear_pointer_item_box` on hide or keyboard hover.
///
/// Reveal guard (`src/ui/preview_window/paint.rs::show_loading_spinner` / `show_failure_mark`,
/// `src/ui/preview_window/event_loop.rs::a_load_is_abandoned`): `HIDDEN_EPOCH`
/// (`src/ui/preview_window/tick.rs`) covers a load landing after a hide was sent, not the race
/// between the hook's hover tick and this loop's frame tick — a pointer can cross a row in between,
/// so a frame for an item the pointer has left is dropped (`pointer_item_holds`) and the hook's next
/// look answers for the new item.
///
/// Also drives move detection: a pointer outside the published box has left the item whatever the
/// move distance says
/// (`src/shell/explorer_hook/probe_trace.rs::pointer_moved_off_the_hovered_item`).
///
/// CONTRACT: no box published (view reported no item, keyboard hover, nothing on screen) is no
/// constraint — `pointer_item_holds` answers `true` and the reveal is governed by `HIDDEN_EPOCH`
/// alone. One packed `PublishedRegion` word (`crate::app::seam::POINTER_ITEM_BOX`), not a locked
/// `Option`: the hook publishes from its own tick, which may take no lock, and a torn box would
/// name a place no item is drawn in.
pub fn publish_pointer_item_box(bounds: (i32, i32, i32, i32)) {
    crate::app::seam::POINTER_ITEM_BOX.publish(Some(bounds));
}

/// Withdraw `POINTER_ITEM_BOX`: the on-screen hover is no longer a pointer's (hide, keyboard
/// preview; `src/ui/preview_window/requests.rs`).
pub(super) fn clear_pointer_item_box() {
    crate::app::seam::POINTER_ITEM_BOX.publish(None);
}

/// Half-open hit test: `left <= x < right && top <= y < bottom`, matching Win32 hit-test
/// convention and `src/shell/explorer_hook/locations.rs::point_in_box`. Used by hold-region and
/// item-box checks and by `src/ui/preview_window/layout.rs::avoiding_text`'s cursor-clear ranking.
pub(super) fn box_holds(x: i32, y: i32, region: (i32, i32, i32, i32)) -> bool {
    let (left, top, right, bottom) = region;

    x >= left && x < right && y >= top && y < bottom
}

/// Whether `(x, y)` is still on the item the on-screen hover was resolved from, read from
/// `POINTER_ITEM_BOX` (see `publish_pointer_item_box`).
///
/// CONTRACT: no published box -> `true` (no constraint). Otherwise the point must satisfy
/// `box_holds` for the published box. Checked by the reveal/wait guards
/// (`pointer_on_the_hovered_item`) and the hook's move check
/// (`src/shell/explorer_hook/probe_trace.rs::pointer_moved_off_the_hovered_item`).
pub fn pointer_item_holds(x: i32, y: i32) -> bool {
    crate::app::seam::POINTER_ITEM_BOX
        .get()
        .map(|region| box_holds(x, y, region))
        .unwrap_or(true)
}

/// The last published `POINTER_ITEM_BOX`, or `None` when no look has answered with a box (see
/// `publish_pointer_item_box`).
///
/// Used by the hook to tell a failed read from a moved pointer: a `None` look that left the same
/// box under the pointer is a failed read of the same item, while a look on another item publishes
/// another box — even an item with no preview of its own
/// (`src/shell/explorer_hook/probe_trace.rs::read_failure_is_the_same_item`).
pub fn pointer_item_box() -> Option<(i32, i32, i32, i32)> {
    crate::app::seam::POINTER_ITEM_BOX.get()
}

/// Whether the cursor is currently on the item the hover was resolved from
/// (`pointer_item_holds`), reading the cursor position.
///
/// CONTRACT: unreadable cursor (`GetCursorPos` failure) -> `true` (holds nothing back).
/// `pinned()` -> `true`: a pin is the item the pointer took up, so a pointer that has since moved
/// onto the pinned window or elsewhere has left nothing that is on screen.
///
/// XREF callers: `src/ui/preview_window/paint.rs::show_loading_spinner` /
/// `show_failure_mark`, `src/ui/preview_window/event_loop.rs::a_load_is_abandoned`.
pub(super) fn pointer_on_the_hovered_item() -> bool {
    if pinned() {
        return true;
    }

    cursor_position()
        .map(|cursor| pointer_item_holds(cursor.x, cursor.y))
        .unwrap_or(true)
}

/// UNIT: document lines per whole wheel notch (`WHEEL_DELTA`) for a text-preview scroll; the
/// caller negates for wheel-up (`src/ui/preview_window/event_loop.rs`). WHY: 3 is the common
/// text-editor step and keeps a screenful to a few notches.
pub(super) const TEXT_SCROLL_LINES_PER_NOTCH: i64 = 3;
/// UNIT: raw wheel delta per notch (Win32 `WHEEL_DELTA`); `TEXT_SCROLL_DELTA` and
/// `PIN_TEXT_SIZE_DELTA` hold raw deltas in these units.
pub(super) const WHEEL_DELTA: i32 = 120;

/// UNIT: logical px. X slack at both ends of the journey corridor (`text_scroll_hold_regions`):
/// keeps the anchor column inside the half-open region (a pointer at rest at the anchor) without
/// widening the row band.
pub(super) const TEXT_SCROLL_ANCHOR_SLACK_PIXELS: f32 = 1.0;
/// UNIT: logical px. Y slack above/below the anchor-to-preview row band; the journey crosses a row
/// of the list, so the band is the hand's, not the preview's.
pub(super) const TEXT_SCROLL_CORRIDOR_SLACK_PIXELS: f32 = 12.0;

/// UNIT: logical px, scaled by the page's DPI. Horizontal slack either side of the scrollbar track
/// in `text_scroll_drag_target` (y must be inside the track). Kept small: the bar is thin, but
/// presses further into text start a selection instead of a scroll drag.
pub(super) const TEXT_SCROLL_BAR_PRESS_SLACK_PIXELS: f32 = 8.0;

/// Convert a distance in logical pixels (96 DPI = 100%) to physical pixels at `dpi`, rounded.
///
/// UNIT: logical px in, physical px out. Margins and hit slacks are hand-sized distances, so they
/// scale with display DPI (a standoff comfortable at 100% is a sliver at 200%). Text glyph size is
/// not scaled here: it is a share of display screen height (`TextMetrics::for_screen_height`).
pub(super) fn logical_px(dpi: u32, logical_pixels: f32) -> i32 {
    (logical_pixels * dpi as f32 / 96.0).round() as i32
}

/// Physical grace past a text preview's far horizontal edge: `logical_px(dpi, configured_pixels)`.
///
/// WHY: crossing the gap to the preview is a movement toward it and the hand can overshoot the far
/// edge — where the scrollbar (a thin target at the frame's right edge) usually waits for a
/// right-of-cursor preview, the common case. A few pixels past would otherwise dismiss the preview.
///
/// CONTRACT: used by `text_scroll_hold_regions` only on the horizontal side away from the anchor
/// (right edge when `anchor.x < preview.left`, left edge when `anchor.x >= preview.right`); an
/// anchor vertically above/below, or within the horizontal span, gets no grace.
pub(super) fn far_edge_grace(dpi: u32, configured_pixels: f32) -> i32 {
    logical_px(dpi, configured_pixels)
}

/// The configured far-edge grace in logical pixels: `CONFIG.text_scroll_far_edge_grace_pixels`
/// (`config.ini` key of the same name; default `40.0`, sanitized `0.0..=1000.0`, non-finite ->
/// default). Falls back to `DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS` on a poisoned `CONFIG` lock.
pub(super) fn configured_far_edge_grace_pixels() -> f32 {
    CONFIG
        .lock()
        .map(|config| config.text_scroll_far_edge_grace_pixels)
        .unwrap_or(DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS)
}

/// Screen rectangle `(left, top, right, bottom)` in screen physical pixels.
pub(crate) type ScreenRegion = (i32, i32, i32, i32);

/// Region a preview is kept off, as the `Avoid` setting measured it off the item, plus whether it
/// is a view column rather than the item's own text.
///
/// GOTCHA: a column (set for `AvoidMode::FilenameColumn`/`AvoidMode::Details` only in a view that
/// draws columns; `src/shell/explorer_hook/views.rs::HoveredItem::avoid_box`) is drawn in by
/// every row, so `src/ui/preview_window/layout.rs::avoiding_text` tests its vertical overlap
/// against the full work-area height and ranks the two side ways ahead of over/under ways (which
/// keep `pos_x` and are clear only when their horizontal span falls outside the column). Item text
/// steps off in either axis (right, left, under, over), ranked by cursor-clear, area, then step.
#[derive(Clone, Copy)]
pub(crate) struct AvoidRegion {
    /// Screen box `(left, top, right, bottom)`.
    pub(crate) region: ScreenRegion,
    /// Whether it is a column of the view rather than the item's own text.
    pub(crate) column: bool,
}

impl AvoidRegion {
    /// Item text box: stepped off in either axis.
    pub(crate) fn text(region: ScreenRegion) -> Self {
        Self {
            region,
            column: false,
        }
    }

    /// View column: every row draws text in it; stepped off to one of its two sides.
    pub(crate) fn column(region: ScreenRegion) -> Self {
        Self {
            region,
            column: true,
        }
    }
}

/// Handle over the two published hold boxes (`crate::app::seam::HOLD_REGION_JOURNEY` and
/// `HOLD_REGION_PREVIEW`), in screen coordinates: `[journey, preview]` for a text preview,
/// `[pinned window box]` (second slot empty) for a pin, both empty when nothing holds the pointer.
///
/// INVARIANT: at most two boxes, each packed whole into one `PublishedRegion` word. Not a `Vec`
/// behind a lock: the Explorer hook reads inside a tick that may take no lock, and the writer is
/// the viewer on the other side of a process boundary where a `Vec`'s length/heap is not shared. A
/// box read half from one publish and half from the next cannot happen.
pub(super) static POINTER_HOLD_REGIONS: HoldRegions = HoldRegions;

/// Handle over the two published hold boxes (see `POINTER_HOLD_REGIONS`).
pub(super) struct HoldRegions;

impl HoldRegions {
    /// CONTRACT: `regions[0]` -> `HOLD_REGION_JOURNEY`, `regions[1]` -> `HOLD_REGION_PREVIEW`;
    /// missing slots are withdrawn (`None`); entries past index 1 are ignored.
    pub(super) fn publish(&self, regions: &[ScreenRegion]) {
        crate::app::seam::HOLD_REGION_JOURNEY.publish(regions.first().copied());
        crate::app::seam::HOLD_REGION_PREVIEW.publish(regions.get(1).copied());
    }

    /// Whether either published box holds `(x, y)` (half-open, `box_holds`).
    fn holds(&self, x: i32, y: i32) -> bool {
        [
            crate::app::seam::HOLD_REGION_JOURNEY.get(),
            crate::app::seam::HOLD_REGION_PREVIEW.get(),
        ]
        .into_iter()
        .flatten()
        .any(|region| box_holds(x, y, region))
    }

    /// Test support: the two slots as last published, to be put back by `restore`.
    #[cfg(test)]
    pub(super) fn get(&self) -> [Option<ScreenRegion>; 2] {
        [
            crate::app::seam::HOLD_REGION_JOURNEY.get(),
            crate::app::seam::HOLD_REGION_PREVIEW.get(),
        ]
    }

    /// Test support: put back slots previously read with `get`.
    #[cfg(test)]
    pub(super) fn restore(&self, regions: [Option<ScreenRegion>; 2]) {
        crate::app::seam::HOLD_REGION_JOURNEY.publish(regions[0]);
        crate::app::seam::HOLD_REGION_PREVIEW.publish(regions[1]);
    }
}

/// Screen point `(x, y)` the on-screen preview was opened from: the hover cursor
/// (`PreviewMessage::Show`) or the center of the keyboard item rect (`PreviewMessage::ShowKeyboard`).
/// Set by `set_text_scroll_anchor`, cleared by `clear_pointer_hold`; basis of the hold-region
/// journey (`text_scroll_hold_regions`).
pub(super) static TEXT_SCROLL_ANCHOR: Lazy<Mutex<Option<(i32, i32)>>> =
    Lazy::new(|| Mutex::new(None));

/// Whether the on-screen text page can scroll (`TextPreviewState::can_scroll`, i.e.
/// `max_first_line() > 0`); gates `TEXT_SCROLL_REGION` in `publish_text_wheel_boxes` and
/// `pointer_hold_is_clear`.
pub(super) static TEXT_PREVIEW_SCROLLABLE: AtomicBool = AtomicBool::new(false);

// `TEXT_PREVIEW_HOLDING`, `WAITING_PREVIEW_HOLDING`, `ENGINE_PAGE_RUNS` and `ENGINE_PAGE_DRAG` are
// seam facts re-exported by the parent module (`src/ui/preview_window.rs`, see `crate::app::seam`):
// the loop writes the text/wait/page-runs facts and the hook reads them; the hook writes
// `ENGINE_PAGE_DRAG` via `note_engine_page_drag` and the loop clears it in `clear_pointer_hold`.
// They were process-local statics before the two-process seam.

/// The two regions that keep a text preview alive: `[corridor, preview]`.
///
/// Corridor: bounding box from `anchor` to the preview's nearest point (`clamp` of the anchor to
/// the preview box), expanded by `TEXT_SCROLL_ANCHOR_SLACK_PIXELS` on x and
/// `TEXT_SCROLL_CORRIDOR_SLACK_PIXELS` on y (logical -> physical via `logical_px`). WHY nearest
/// point, not the far corner: a two-corner union covers every row beside the preview down to its
/// bottom, so those files would stop previewing while the page is up. Preview region: the preview
/// box plus `far_edge_grace` on the horizontal far side (see `far_edge_grace`).
///
/// ORDER: journey first, preview second (`HoldRegions::publish`).
pub(super) fn text_scroll_hold_regions(
    preview: ScreenRegion,
    anchor: (i32, i32),
    far_edge_grace: i32,
    dpi: u32,
) -> [ScreenRegion; 2] {
    let (left, top, right, bottom) = preview;

    // Preview box; the far horizontal edge (the one opposite the anchor) gets the overshoot grace.
    let preview_region = if anchor.0 < left {
        (left, top, right + far_edge_grace, bottom)
    } else if anchor.0 >= right {
        (left - far_edge_grace, top, right, bottom)
    } else {
        (left, top, right, bottom)
    };

    // Journey: anchor -> nearest point of the preview only, so a pointer beside the preview
    // crosses one row of the list and nothing else.
    let near_x = anchor.0.clamp(left, right);
    let near_y = anchor.1.clamp(top, bottom);

    let anchor_slack = logical_px(dpi, TEXT_SCROLL_ANCHOR_SLACK_PIXELS);
    let corridor_slack = logical_px(dpi, TEXT_SCROLL_CORRIDOR_SLACK_PIXELS);

    let corridor = (
        anchor.0.min(near_x) - anchor_slack,
        anchor.1.min(near_y) - corridor_slack,
        anchor.0.max(near_x) + anchor_slack,
        anchor.1.max(near_y) + corridor_slack,
    );

    [corridor, preview_region]
}

/// Publish the pointer-hold facts and wheel boxes for the current media:
/// `TEXT_PREVIEW_SCROLLABLE`, `TEXT_PREVIEW_HOLDING`, `WAITING_PREVIEW_HOLDING`,
/// `POINTER_HOLD_REGIONS`, `TEXT_SCROLL_REGION` and `TEXT_SIZE_REGION`.
///
/// CONTRACT: the Explorer hook (`preview_pointer_hold`) and the wheel hook (`src/shell/wheel_input.rs`)
/// read these lock-free. A full-mode text page (`text_state.is_some()`) holds through
/// `[corridor, preview]`; its preview box is `TEXT_SCROLL_REGION` when `can_scroll`, and
/// `TEXT_SIZE_REGION` only when pinned (`publish_text_wheel_boxes`). A loading wait
/// (`MediaType::Loading`) publishes no region of its own: it holds through `POINTER_ITEM_BOX`
/// (`preview_pointer_hold`), because the spinner sits at the hand and follows it. A pinned window
/// replaces the regions with its whole window box (`pinned_window_box`) so the wheel boxes cover
/// the pin the way a hover page's do.
///
/// ORDER/callers: heartbeat or hold-key change, pin take-up and box changes in
/// `src/ui/preview_window/event_loop.rs`; cold-pin take-up in `src/ui/preview_window/pin_install.rs`;
/// a hidden window clears the hold first (below).
pub(super) unsafe fn publish_pointer_hold(hwnd: HWND) {
    // GOTCHA: visibility is asked of `drawn_in` — the window the media is drawn in: `pinned_window()`
    // for a pin (its own window hides `PREVIEW_HWND`; see `take_up_pinned_window`), else the passed
    // `hwnd` — not of the media. A hidden window (an engine document lives in its own window; an
    // own-window pin puts the preview window down) means nothing of ours is under the pointer: clear
    // the hold, or a hold left standing over a document makes a preview the pointer can never close,
    // since the pointer arriving is what the hold refuses. Same window question as
    // `src/ui/preview_window/hover_facts.rs::cursor_preview_hover` (see `pinned_window`).
    let drawn_in = if pinned() { pinned_window() } else { hwnd };
    if !IsWindowVisible(drawn_in).as_bool() {
        clear_pointer_hold();
        return;
    }

    let (text, waiting) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            let media = media.as_ref()?;
            Some((
                media
                    .text_state
                    .as_ref()
                    .map(|state| (state.dpi, state.can_scroll())),
                media.media_type.is_loading(),
            ))
        })
        .unwrap_or((None, false));

    // `TEXT_PREVIEW_SCROLLABLE` gates the wheel's scroll region (only a page that can move takes
    // the wheel); `TEXT_PREVIEW_HOLDING` covers any full-mode text page, since selecting and
    // copying need the pointer to rest on the page whether or not it scrolls.
    TEXT_PREVIEW_SCROLLABLE.store(
        text.map(|(_, can_scroll)| can_scroll).unwrap_or(false),
        Ordering::Release,
    );
    TEXT_PREVIEW_HOLDING.store(text.is_some(), Ordering::Release);
    WAITING_PREVIEW_HOLDING.store(waiting, Ordering::Release);

    let mut keep_alive = if let Some((dpi, _)) = text {
        let mut rect = RECT::default();
        GetWindowRect(hwnd, &mut rect)
            .ok()
            .map(|_| (rect.left, rect.top, rect.right, rect.bottom))
            .map(|preview| {
                let anchor = TEXT_SCROLL_ANCHOR
                    .lock()
                    .ok()
                    .and_then(|anchor| *anchor)
                    // No anchor (page already on screen before this started): the preview's
                    // top-left corner stands in. The corridor collapses to a small box around that
                    // corner and the preview gets no far-edge grace (anchor.x is inside the span).
                    .unwrap_or((preview.0, preview.1));

                text_scroll_hold_regions(
                    preview,
                    anchor,
                    far_edge_grace(dpi, configured_far_edge_grace_pixels()),
                    dpi,
                )
                .to_vec()
            })
    } else {
        // A wait publishes no region of its own: it holds through the waited-for item box,
        // which the hook checks itself (`preview_pointer_hold`). The spinner follows the hand, so
        // its own box would be one the pointer could never leave.
        None
    };

    // Pinned: replace the hover regions with the whole pinned window box (`pinned_window_box().0`,
    // which includes a sound card's playlist band). A pin is a user-placed, user-read window, not a
    // drag-chosen hover journey, and the box is what the wheel regions use for a text page in a
    // pin. GOTCHA: `pinned_window_box()` is `None` with no pin state; the hover regions built from
    // `hwnd` stay then.
    if pinned() {
        if let Some((window, _, _)) = pinned_window_box() {
            keep_alive = Some(vec![(window.0, window.1, window.2, window.3)]);
        }
    }

    let box_at_hand = keep_alive
        .as_ref()
        .and_then(|regions| regions.last().copied());
    POINTER_HOLD_REGIONS.publish(keep_alive.as_deref().unwrap_or_default());

    publish_text_wheel_boxes(
        box_at_hand,
        TEXT_PREVIEW_SCROLLABLE.load(Ordering::Acquire),
        TEXT_PREVIEW_HOLDING.load(Ordering::Acquire),
        pinned(),
    );
}

/// Publish or withdraw the two wheel-claim boxes for text previews from four plain values (a rule
/// rather than a window reading, so it is unit-testable; see
/// `src/ui/preview_window/tests/pin_zoom.rs::a_short_page_is_still_a_page_a_ctrl_wheel_resizes`).
///
/// CONTRACT: `TEXT_SCROLL_REGION.publish(if scrollable { region } else { None })`;
/// `TEXT_SIZE_REGION.publish(if holding && pinned { region } else { None })`. `region` is the
/// preview's own box (the last hold region, never the journey) or the pinned window box. The two
/// regions are separate: a scrolling page hands the wheel its scroll; a pinned page that fits its
/// box has no scroll but still enlarges with `Ctrl`+wheel over `TEXT_SIZE_REGION`; a hover that
/// fits gets neither (size requires `pinned`).
pub(super) fn publish_text_wheel_boxes(
    region: Option<ScreenRegion>,
    scrollable: bool,
    holding: bool,
    pinned: bool,
) {
    crate::app::seam::TEXT_SCROLL_REGION.publish(if scrollable { region } else { None });
    crate::app::seam::TEXT_SIZE_REGION.publish(if holding && pinned { region } else { None });
}

/// Remember `(x, y)` in screen px the preview was opened from (`TEXT_SCROLL_ANCHOR`); ignored if
/// the lock is poisoned.
pub(super) fn set_text_scroll_anchor(x: i32, y: i32) {
    if let Ok(mut anchor) = TEXT_SCROLL_ANCHOR.lock() {
        *anchor = Some((x, y));
    }
}

/// Whether no pointer hold is published at all: `TEXT_PREVIEW_SCROLLABLE`,
/// `TEXT_PREVIEW_HOLDING`, `WAITING_PREVIEW_HOLDING`, `ENGINE_PAGE_DRAG`, both hold regions and
/// both wheel boxes are clear. `POINTER_ITEM_BOX` is not tested (not a hold by itself).
///
/// Used by the loop's heartbeat (`src/ui/preview_window/event_loop.rs`, `POINTER_HOLD_HEARTBEAT_MS`
/// = 500 ms) to skip a publish when nothing of ours is on screen and the hold is already clear.
pub(super) fn pointer_hold_is_clear() -> bool {
    !TEXT_PREVIEW_SCROLLABLE.load(Ordering::Acquire)
        && !TEXT_PREVIEW_HOLDING.load(Ordering::Acquire)
        && !WAITING_PREVIEW_HOLDING.load(Ordering::Acquire)
        && !ENGINE_PAGE_DRAG.load(Ordering::Acquire)
        && crate::app::seam::HOLD_REGION_JOURNEY.get().is_none()
        && crate::app::seam::HOLD_REGION_PREVIEW.get().is_none()
        && crate::app::seam::TEXT_SCROLL_REGION.get().is_none()
        && crate::app::seam::TEXT_SIZE_REGION.get().is_none()
}

/// Withdraw every pointer-hold fact and box: the three hold flags, `ENGINE_PAGE_DRAG`, both hold
/// regions, both wheel boxes, and the scroll anchor. Called when a preview comes down or its window
/// is hidden (`src/ui/preview_window/event_loop.rs`, `src/ui/preview_window/window_proc.rs`,
/// `src/ui/preview_window/pin_lifecycle.rs`, `publish_pointer_hold` itself).
pub(super) fn clear_pointer_hold() {
    TEXT_PREVIEW_SCROLLABLE.store(false, Ordering::Release);
    TEXT_PREVIEW_HOLDING.store(false, Ordering::Release);
    WAITING_PREVIEW_HOLDING.store(false, Ordering::Release);
    // GOTCHA: the drag latch is cleared here too, not only by the hook tick that sees the buttons
    // up: whatever the hand was doing to a preview that is being taken down ends with it, so every
    // caller's withdrawal is complete against a stale latch.
    ENGINE_PAGE_DRAG.store(false, Ordering::Release);
    POINTER_HOLD_REGIONS.publish(&[]);
    // The wheel hook's two boxes go with the hold: a wheel turned over a preview that is no longer
    // there belongs to the listing.
    crate::app::seam::TEXT_SCROLL_REGION.publish(None);
    crate::app::seam::TEXT_SIZE_REGION.publish(None);
    if let Ok(mut anchor) = TEXT_SCROLL_ANCHOR.lock() {
        *anchor = None;
    }
}

/// Whether `(x, y)` is inside a region that keeps the current preview alive; lock-free for the
/// Explorer hook's poll tick.
///
/// ORDER/CONTRACT:
/// 1. `TEXT_PREVIEW_HOLDING` set: answer is `POINTER_HOLD_REGIONS.holds(x, y)` only (journey +
///    preview for a hover, pinned window box for a pin); engine/wait rules are skipped.
/// 2. Running engine page: `ENGINE_PAGE_RUNS` set and `engine_page_holds` true for `(x, y)`,
///    `crate::app::seam::preview_screen_rect().unwrap_or((0, 0, 0, 0))`, `true`, `ENGINE_PAGE_DRAG`.
///    A running page is held through its engine rect and through a drag that began in it (the
///    drag may orbit/pan outside); non-running engine docs (SVG, font specimen) are dismissed on
///    pointer arrival as before.
/// 3. Waiting spinner: `WAITING_PREVIEW_HOLDING` && the published `POINTER_ITEM_BOX` holds
///    `(x, y)`. No published item box is NOT a hold (reverse of the reveal rule): a hold makes the
///    hook leave the mouse alone, so it is taken only on an answer; dismissing an unread wait costs
///    a cached page read again, the other reading costs a preview nothing can close.
///
/// The hold regions are never published for an engine page: `TEXT_SCROLL_REGION` /
/// `TEXT_SIZE_REGION` belong to the wheel, and a running page's wheel is the page's own (see
/// `engine_page_holds`).
pub fn preview_pointer_hold(x: i32, y: i32) -> bool {
    if TEXT_PREVIEW_HOLDING.load(Ordering::Acquire) {
        return POINTER_HOLD_REGIONS.holds(x, y);
    }

    // Page rule: `ENGINE_PAGE_RUNS` and `PREVIEW_SCREEN_RECT` are both published seam facts
    // (loop-written, read through the serving block); the rect comes from
    // `crate::app::seam::preview_screen_rect()` = `PREVIEW_SCREEN_RECT`, NOT the process-local
    // `src/ui/preview_window/requests.rs::preview_screen_rect` (which asks this process's own
    // engine/windows and is `None` in a two-process run's hook process). GOTCHA: the published rect
    // can be up to one preview tick stale; `ENGINE_PAGE_RUNS` gates first, and a running page
    // implies an engine window is shown, so a stale `None` only lasts until the next tick.
    if ENGINE_PAGE_RUNS.load(Ordering::Acquire)
        && engine_page_holds(
            x,
            y,
            crate::app::seam::preview_screen_rect().unwrap_or((0, 0, 0, 0)),
            true,
            ENGINE_PAGE_DRAG.load(Ordering::Acquire),
        )
    {
        return true;
    }

    WAITING_PREVIEW_HOLDING.load(Ordering::Acquire)
        && pointer_item_box().is_some_and(|item| box_holds(x, y, item))
}

/// CONTRACT: `runs && (box_holds(x, y, rect) || dragging)`. A document that runs is held through
/// the engine's rect and through a drag (`dragging` is `ENGINE_PAGE_DRAG`, armed by the hook only on
/// a press inside the engine rect while `crate::app::seam::the_engine_page_runs()` holds).
///
/// WHY a separate predicate, never a published region: `TEXT_SCROLL_REGION`/`TEXT_SIZE_REGION` are
/// read by the wheel hook, and a running page's wheel is the page's own — publishing its rect there
/// would turn a page scroll into a scroll of the text preview behind it.
pub(super) fn engine_page_holds(
    x: i32,
    y: i32,
    rect: (i32, i32, i32, i32),
    runs: bool,
    dragging: bool,
) -> bool {
    if !runs {
        return false;
    }

    box_holds(x, y, rect) || dragging
}

/// Publish `ENGINE_PAGE_DRAG` (Release): whether a drag that began on an engine-drawn running page
/// is still down. Written each tick by the hook after reading the buttons
/// (`src/shell/explorer_hook/main_loop.rs`); read by `preview_pointer_hold`.
///
/// CONTRACT: the hook arms on a press while `crate::app::seam::the_engine_page_runs()` holds and the
/// pointer is inside `crate::app::seam::preview_screen_rect()`; a tick with no mouse button down
/// disarms; a tick between leaves the latch as-is (a drag that wandered off the page). WHY
/// hook-owned: a drag's page is where the drag began; later motion is orbiting/panning, not a new
/// item under the pointer.
pub fn note_engine_page_drag(down: bool) {
    ENGINE_PAGE_DRAG.store(down, Ordering::Release);
}

/// Re-render the on-screen text preview at `first_line` and repaint it; the window box does not
/// move. Returns without drawing when `first_line` is unchanged or no text state is installed.
///
/// Held draw: `render_scrolled_held` uses the cached `DOCUMENTS` entry instead of stat-ing the file
/// (cache miss falls back to `document()`), and with `PaintedFrame` shifts the on-screen rows when
/// `the_shift_of` accepts it, repainting only the incoming band
/// (`src/text/text_preview/frame.rs::the_shift_of`). WHY: a held-arrow press is mostly a one-line
/// scroll; repainting every run of a screenful cost 4.5 ms of a 6.9 ms press.
///
/// GUARD: after the render the media lock is re-taken and the frame is dropped unless `path` still
/// matches (`text_state.path`), so a hover/pin move during the render cannot install a stale frame.
pub(super) unsafe fn scroll_text_preview(hwnd: HWND, first_line: usize) {
    // Snapshot under the media lock, then drop it before styling/painting. `painted` holds the
    // on-screen frame as an `Arc` handle (not a copy; a screenful is ~1.5 MB) plus its overlay
    // state.
    let Some((path, options, screen_height, width, height, current, painted)) =
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media.as_ref().and_then(|media| {
                let scroll = media.text_state.as_ref()?;
                let painted = media.current_frame().cloned().map(|frame| {
                    (
                        frame,
                        scroll.first_line,
                        scroll.lines.clone(),
                        scroll.selection,
                        scroll.find.highlights(),
                    )
                });
                Some((
                    scroll.path.clone(),
                    scroll.options,
                    scroll.screen_height,
                    scroll.width,
                    scroll.height,
                    scroll.first_line,
                    painted,
                ))
            })
        })
    else {
        return;
    };

    if first_line == current {
        return;
    }

    // Selection and find highlights are document places (`Selection`, `FindHighlights`), kept
    // as-is; the re-rendered frame draws them at the new scroll offset. Find is painted under
    // selection in the same frame (`RunMark` precedence), never over it afterwards.
    let Some((selection, find)) = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .map(|state| (state.selection, state.find.highlights()))
    }) else {
        return;
    };

    // Empty selection == no selection (same `Selection::is_empty` test `paint` uses).
    let selection = selection.filter(|selection| !selection.is_empty());

    // Offer a shift (`PaintedFrame`) only when the on-screen frame carries no selection or find
    // highlight; `the_shift_of` also refuses it when the new overlay differs, so a page with either
    // overlay painted is re-rendered rather than shifted.
    let painted = match painted.as_ref() {
        Some((frame, first_line, lines, selection, find))
            if selection.is_none_or(|selection| selection.is_empty()) && find.is_none() =>
        {
            Some(text_preview::PaintedFrame {
                pixels: &frame.pixels,
                width: frame.width,
                height: frame.height,
                first_line: *first_line,
                lines,
                selection: None,
                find: None,
            })
        }
        _ => None,
    };

    // Held: a held document instead of stat-ing the file (falls back on cache miss); a scroll is
    // not a fresh look at the file (`render_scrolled_held`).
    let Some(frame) = text_preview::render_scrolled_held(
        painted,
        &path,
        first_line,
        width,
        height,
        screen_height,
        options,
        selection,
        find,
    ) else {
        return;
    };

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        let Some(media) = media.as_mut() else {
            return;
        };

        // The hover/pin may have moved on while the frame was rendered; drop a stale frame.
        if media.text_state.as_ref().map(|state| &state.path) != Some(&path) {
            return;
        }

        media.frames[0] = Arc::new(ImageFrame::new(frame.pixels, frame.width, frame.height, 0));

        if let Some(state) = media.text_state.as_mut() {
            state.first_line = frame.first_line;
            state.visible_lines = frame.visible_lines;
            state.scrollbar = frame.scrollbar;
            state.lines = frame.lines;
            state.selection = selection;
        }
    }

    render_layered_preview(hwnd);
}

/// Re-lay out a pinned text page in its new box (`content` = band box): window drag, maximize,
/// restore, size reset, or a move to a display of another height. Keeps `first_line`, selection,
/// and the reader's font size.
///
/// WHY in place, not a reload: `relayout_pinned_media` returns `None` for Text on
/// `PinRelayoutRoad::BoxChange` (`src/ui/preview_window/pin_install.rs`) because a load starts at
/// document line 0 and would land over the line just drawn; this keeps the reader's place.
///
/// A box decides lines/columns, not font size: glyph size is a fixed share of the display's
/// `screen_height` (`TextMetrics::for_screen_height`), so a resize re-lays out and re-wraps rather
/// than stretching the old frame (as `compose_media_into_band` does for other kinds).
/// `pinned_screen_height()` overrides the drawn height when the pin moved displays; a pin-less
/// test/caller keeps the drawn height. No-op when box and screen height are unchanged.
///
/// Cache behaviour: `render_scrolled` calls `document()`, which stats the path and reuses the
/// `DOCUMENTS` + `styled_window` caches on a hit (re-reads/parses on a miss). The band the frame
/// lands in is the box it is drawn for, so the follow-up paint composes it row for row.
pub(super) fn relayout_text_for_the_box(content: ScreenRegion) {
    let width = (content.2 - content.0).max(1) as u32;
    let height = (content.3 - content.1).max(1) as u32;

    // Drop the media lock before layout/paint. No `text_state` (another media kind, or no page)
    // returns early so other resizes keep their plain repaint.
    let Some((path, options, drawn_screen_height, drawn, first_line, selection, find)) =
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| {
                    (
                        state.path.clone(),
                        state.options,
                        state.screen_height,
                        (state.width, state.height),
                        state.first_line,
                        state.selection,
                        state.find.highlights(),
                    )
                })
        })
    else {
        return;
    };

    // Pinned display height when a pin is standing (a move to another display re-lays out at that
    // display's share even with the same box); a caller with no pin keeps the drawn height.
    let screen_height = pinned_screen_height().unwrap_or(drawn_screen_height);

    // Already drawn for this box at this screen height: nothing to do.
    if drawn == (width, height) && drawn_screen_height == screen_height {
        return;
    }

    // Find highlights are document places; pass them through so an open find bar keeps its marks on
    // the same lines across the new wrap (`FindState`, `FindHighlights`).
    let Some(frame) = text_preview::render_scrolled(
        &path,
        first_line,
        width,
        height,
        screen_height,
        options,
        selection,
        find,
    ) else {
        return;
    };

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        let Some(media) = media.as_mut() else {
            return;
        };

        // The pin may have moved to another file while this page was laid out; drop the stale frame.
        if media.text_state.as_ref().map(|state| &state.path) != Some(&path) {
            return;
        }

        media.frames[0] = Arc::new(ImageFrame::new(frame.pixels, frame.width, frame.height, 0));

        if let Some(state) = media.text_state.as_mut() {
            state.screen_height = screen_height;
            state.width = frame.width;
            state.height = frame.height;
            state.first_line = frame.first_line;
            state.visible_lines = frame.visible_lines;
            state.scrollable_lines = frame.scrollable_lines;
            state.scrollbar = frame.scrollbar;
            state.lines = frame.lines;
        }
    }
}

/// UNIT: document lines per loop tick while a selection drag is held vertically outside the page.
/// Step returned by `text_drag_step`; 3 lines/tick reaches a long page yet stays slow enough for a
/// hand to stop.
const TEXT_DRAG_LINES_PER_TICK: i64 = 3;

/// Where a selection drag currently asks the page to scroll, and the point to grow the selection
/// to afterwards; `None` when not selecting, no drag pointer, or the pointer is not vertically
/// outside the box.
///
/// CONTRACT: `y < 0` -> `(-TEXT_DRAG_LINES_PER_TICK, -1)`; `y >= height` ->
/// `(+TEXT_DRAG_LINES_PER_TICK, height + 1)`; any other y -> `None` (x is not tested, so dragging
/// out the side with y inside does not scroll). Result target = `state.scrolled_by(step)` (clamped
/// to document), point = `(pointer x, edge y)`.
///
/// WHY the edge point, not the pointer point: the frame is scrolled one step, and the nearest line
/// to a point one pixel past the edge is the line that just entered; growing to the pointer's old
/// line first would leave the far end standing still while the text moves under it
/// (`text_preview::position_in`, `step_text_drag_selection`).
pub(super) fn text_drag_step() -> Option<(usize, (i32, i32))> {
    let Ok(media) = CURRENT_MEDIA.lock() else {
        return None;
    };
    let state = media.as_ref().and_then(|media| media.text_state.as_ref())?;
    if !state.selecting {
        return None;
    }

    let (x, y) = state.drag_pointer?;
    let (step, edge) = if y < 0 {
        (-TEXT_DRAG_LINES_PER_TICK, -1)
    } else if y >= state.height as i32 {
        (TEXT_DRAG_LINES_PER_TICK, state.height as i32 + 1)
    } else {
        return None;
    };

    Some((state.scrolled_by(step), (x, edge)))
}

/// Follow a selection drag carried past the page's top/bottom edge: scroll one step in the drag's
/// direction (`scroll_text_preview`), then grow the selection to the edge point `text_drag_step`
/// returned (`extend_text_selection`) and repaint only when the selection changed. Nothing is
/// repainted when not dragging, or when the scroll is clamped at the document end and the selection
/// is unchanged (the selection state's drag pointer is still updated by `extend_text_selection`).
pub(super) unsafe fn step_text_drag_selection(hwnd: HWND) {
    let Some((line, point)) = text_drag_step() else {
        return;
    };

    scroll_text_preview(hwnd, line);

    if extend_text_selection(point.0, point.1) == Some(true) {
        repaint_text_preview(hwnd);
    }
}

/// The pinned page font-size percent after `notches` steps (`notches > 0` larger, `< 0` smaller,
/// `0` unchanged) through `FONT_SIZE_CHOICES` (`src/shell/tray/ids.rs`, the tray's `Font Size` row,
/// sorted largest first). One step moves to the next choice strictly above/below the current
/// percent; a current value between choices (hand-edited `config.ini`) steps to the adjacent
/// choice in the wheel's direction.
///
/// CONTRACT: never leaves the list's ends (`400` max, `70` min); a notch past an end leaves the size
/// unchanged.
pub(super) fn text_size_after_notches(current: u32, notches: i32) -> u32 {
    let steps = || FONT_SIZE_CHOICES.iter().map(|(percent, _)| *percent);
    let mut size = current;

    for _ in 0..notches.abs() {
        size = if notches > 0 {
            steps()
                .filter(|percent| *percent > size)
                .min()
                .unwrap_or(size)
        } else {
            steps()
                .filter(|percent| *percent < size)
                .max()
                .unwrap_or(size)
        };
    }

    size
}

/// Draw the pinned page again at the next `FONT_SIZE_CHOICES` step in `notches`' direction
/// (`redraw_pinned_page(hwnd, Some(percent))`), keeping box, scroll line, selection.
///
/// CONTRACT: no text page (`reader_text_size()` `None`) or no size change -> no redraw. Caller
/// passes only `delta.signum()` (`src/ui/preview_window/event_loop.rs`), so one step happens per
/// tick in which any non-zero wheel delta was drained, not per whole notch: a high-resolution
/// wheel's sub-notch delta (`< WHEEL_DELTA`) still steps once (`PIN_TEXT_SIZE_DELTA`).
///
/// WHY the size is the pin's own: held in the page's `options.font_scale_percent`, carried across
/// walk steps (`src/ui/preview_window/pin_install.rs::keep_text_place`) until the pin ends or the
/// tray's `Font Size` row overrides it.
pub(super) unsafe fn step_pinned_text_size(hwnd: HWND, notches: i32) {
    let Some(size) = reader_text_size() else {
        return;
    };

    let percent = text_size_after_notches(size, notches);
    if percent != size {
        redraw_pinned_page(hwnd, Some(percent));
    }
}

/// Re-render a pinned text page from the current configuration options, keeping `first_line`,
/// selection and (unless overridden) the reader's font size.
///
/// A page's glyphs and Markdown are baked into its frame, so a `TextTheme` or `MarkdownMode` change
/// is a re-render, not a repaint of the held frame
/// (`src/shell/tray/commands/setters.rs::set_theme`, `set_markdown_mode`). CONTRACT: pins only
/// (`pinned()` guard; a hover is rebuilt from its own load at configured size); no-op when
/// `options == before` (every other config setting leaves `options` equal).
///
/// `font_scale` `Some(percent)` overrides the page's own size from the tray's `Font Size` row
/// (`set_text_font_scale` / `TrayTextSize` / config diff) or from Ctrl+wheel
/// (`step_pinned_text_size`); the reader's own size then goes with the pick as when the pin is
/// closed (see `keep_text_place`). `full_mode` stays the page's own: it is
/// not a config setting (`current_text_options` derives it from `pinned()`).
///
/// The render runs with the media lock dropped; after re-locking, the frame is dropped unless
/// `text_state.path` still matches. Find highlights are passed through so a redraw at another
/// size/theme keeps the open find bar's marks (`FindHighlights`).
pub(super) unsafe fn redraw_pinned_page(hwnd: HWND, font_scale: Option<u32>) {
    // Pins only: a hover is rebuilt from its own load at configuration size, not redrawn here.
    if !pinned() {
        return;
    }

    let Some((path, before, screen_height, width, height, first_line, selection, find)) =
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media.as_ref().and_then(|media| {
                media.text_state.as_ref().map(|state| {
                    (
                        state.path.clone(),
                        state.options,
                        state.screen_height,
                        state.width,
                        state.height,
                        state.first_line,
                        state.selection,
                        state.find.highlights(),
                    )
                })
            })
        })
    else {
        return;
    };

    let configured = current_text_options();
    let options = TextPreviewOptions {
        theme: configured.theme,
        markdown_mode: configured.markdown_mode,
        font_scale_percent: font_scale.unwrap_or(before.font_scale_percent),
        // `full_mode` is not a config option (`current_text_options` sets it from `pinned()`);
        // keep the page's own value.
        full_mode: before.full_mode,
    };
    if options == before {
        return;
    }

    // Drop the media lock before rendering a screenful of text (the paint path takes the same lock
    // in `scroll_text_preview`). Pass find highlights: same document, keep its search marks.
    let Some(frame) = text_preview::render_scrolled(
        &path,
        first_line,
        width,
        height,
        screen_height,
        options,
        selection,
        find,
    ) else {
        return;
    };

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        let Some(media) = media.as_mut() else {
            return;
        };

        // The pin may have moved to another file while this page was drawn; drop the stale frame.
        if media.text_state.as_ref().map(|state| &state.path) != Some(&path) {
            return;
        }

        media.frames[0] = Arc::new(ImageFrame::new(frame.pixels, frame.width, frame.height, 0));

        if let Some(state) = media.text_state.as_mut() {
            state.options = options;
            state.first_line = frame.first_line;
            state.visible_lines = frame.visible_lines;
            state.scrollbar = frame.scrollbar;
            state.lines = frame.lines;
        }
    }

    render_layered_preview(hwnd);
}

/// Re-render the on-screen text preview in place with its current selection, and repaint. Uses
/// `render_scrolled_held(None, ...)` (no `PaintedFrame` shift) because selection is painted into
/// the frame; only `state.lines` is updated (`first_line` and scroll fields unchanged). Cached
/// styled windows (`styled_window`) make the re-render cheap after the first pass.
pub(super) unsafe fn repaint_text_preview(hwnd: HWND) {
    let Some((path, options, screen_height, width, height, first_line, selection, find)) =
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media.as_ref().and_then(|media| {
                media.text_state.as_ref().map(|state| {
                    (
                        state.path.clone(),
                        state.options,
                        state.screen_height,
                        state.width,
                        state.height,
                        state.first_line,
                        state.selection,
                        state.find.highlights(),
                    )
                })
            })
        })
    else {
        return;
    };

    // Held document, no shift: a selection painted into the page is re-rendered from the text
    // already held, not a fresh file look (`render_scrolled_held`; cache miss falls back to
    // `document`).
    let Some(frame) = text_preview::render_scrolled_held(
        None,
        &path,
        first_line,
        width,
        height,
        screen_height,
        options,
        selection,
        find,
    ) else {
        return;
    };

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        let Some(media) = media.as_mut() else {
            return;
        };

        if media.text_state.as_ref().map(|state| &state.path) != Some(&path) {
            return;
        }

        media.frames[0] = Arc::new(ImageFrame::new(frame.pixels, frame.width, frame.height, 0));

        if let Some(state) = media.text_state.as_mut() {
            state.lines = frame.lines;
        }
    }

    render_layered_preview(hwnd);
}

/// If media/frame point `(x, y)` (the caller maps window coords via
/// `src/ui/preview_window/window_proc.rs::media_point`) is on the scrollbar column, returns the
/// document line the press jumps/drags to; `None` when no text page/scrollbar or outside the track.
///
/// CONTRACT: horizontal hit is `x` in `[left - slack, right + slack)` and `y` in `[top, bottom)` of
/// `scrollbar.track`; `slack` = `(TEXT_SCROLL_BAR_PRESS_SLACK_PIXELS * scroll.dpi as f32 / 96.0).round()`.
/// Line computed by `src/text/text_preview/layout.rs::scroll_line_at_track_y`.
pub(super) fn text_scroll_drag_target(x: i32, y: i32) -> Option<usize> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        let media = media.as_ref()?;
        let scroll = media.text_state.as_ref()?;
        let scrollbar = scroll.scrollbar?;

        // Slack either side of the track (the bar is thin); a press further into the text starts a
        // selection instead (`src/ui/preview_window/window_proc.rs`).
        let slack = (TEXT_SCROLL_BAR_PRESS_SLACK_PIXELS * scroll.dpi as f32 / 96.0).round() as i32;
        let (left, top, right, bottom) = scrollbar.track;
        if x < left - slack || x >= right + slack || y < top || y >= bottom {
            return None;
        }

        Some(text_preview::scroll_line_at_track_y(
            scrollbar.track,
            scrollbar.thumb,
            y,
            scroll.visible_lines,
            scroll.scrollable_lines,
        ))
    })
}

/// Document line for a scrollbar drag to media/frame `y` (window caller passes `media_y`), or `None`
/// when no text page/scrollbar.
/// XREF: `src/text/text_preview/layout.rs::scroll_line_at_track_y` (thumb-centered ratio, clamped).
pub(super) fn drag_target_for_y(y: i32) -> Option<usize> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        let scroll = media.as_ref()?.text_state.as_ref()?;
        let scrollbar = scroll.scrollbar?;
        Some(text_preview::scroll_line_at_track_y(
            scrollbar.track,
            scrollbar.thumb,
            y,
            scroll.visible_lines,
            scroll.scrollable_lines,
        ))
    })
}

/// Set `TextPreviewState::dragging`; returns the previous value (`false` when no text page or
/// poisoned lock). The window proc reads the previous value to know whether a drag was running
/// (`src/ui/preview_window/window_proc.rs`).
pub(super) fn set_text_scroll_dragging(dragging: bool) -> bool {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return false;
    };

    media
        .as_mut()
        .and_then(|media| media.text_state.as_mut())
        .map(|scroll| {
            let was = scroll.dragging;
            scroll.dragging = dragging;
            was
        })
        .unwrap_or(false)
}

/// Whether the on-screen text page has an active scrollbar drag (`TextPreviewState::dragging`);
/// false when no text page or poisoned lock.
pub(super) fn is_text_scroll_dragging() -> bool {
    CURRENT_MEDIA
        .lock()
        .map(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.dragging)
                .unwrap_or(false)
        })
        .unwrap_or(false)
}
