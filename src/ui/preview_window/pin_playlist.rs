//! Playlist band under a pinned sound's card: rows of the pin's walk, press/pick, height drag,
//! wheel notches, search pill, and row-name marquees (hovered, picked, showing, menu-named).
//!
//! Session statics (`OPEN`, `HEIGHT`, `CEILING`, `DIRTY`, `PROBED`, `STEPPED`) outlive pins:
//! opened from the card menu (`toggle`) or on take-up by `open_for_the_card` when
//! `Always Open Playlist` is on. Rows are per-pin:
//! `refresh_the_rows` reconciles each tick; `PinPlaylist::hold_the_walk` rebuilds rows only when the
//! order moves or `PROBED` advances, because `pin_chrome::playlist_row` costs a probe lookup + stat
//! per file and paint must not pay for it.
//!
//! UNIT/WHY: `HEIGHT`/`CEILING` are physical px clamped against the work area when stored (`toggle`;
//! `drag` clamps against `CEILING`). Reads (`playlist_band_height`, `pin_playlist_band`,
//! `pin_playlist_keep_alive_try`, published each tick for
//! `src/shell/wheel_input.rs::wheel_hook_proc`) never call `work_area_at` (desktop walk).

use super::*;
use std::sync::atomic::{AtomicBool, AtomicI32, AtomicU64};

/// Band-is-up session flag: flipped by `toggle`; read by `playlist_band_height`,
/// `the_band_is_open`, `playlist_band_is_open`, `open_for_the_card`, `the_file_a_menu_named`,
/// `pin_playlist_keep_alive_try`.
static OPEN: AtomicBool = AtomicBool::new(false);

/// Band height as last left (`toggle`/`drag`), physical px; 0 = never opened. Clamped where stored
/// (`floor..=CEILING`), not on read (`playlist_band_height` returns `.max(0)`).
static HEIGHT: AtomicI32 = AtomicI32::new(0);

/// Max band height, physical px: `snapped_playlist_height(work_area_height * MOST_OF_THE_DISPLAY)`
/// (0.9) of the display the band was opened on, floored at `TWO_ROWS` (`toggle`); `drag` clamps
/// against it so a height remembered from a larger display still fits without calling
/// `work_area_at`.
static CEILING: AtomicI32 = AtomicI32::new(0);

/// Band owes the tick one paint (`the_box_has_moved`, each prober reading). Boolean, not a count:
/// a tick owes one paint however many changes asked for it.
///
/// WHY separate from card dirty flags: the band is painted from the pin window even when the sound
/// is held and the loop otherwise repaints nothing; `the_tick_is_owed_a_repaint` answers it even
/// while closed so the window shrinks back.
static DIRTY: AtomicBool = AtomicBool::new(false);

/// Count of prober readings landed (`start_the_prober`, monotonic). `refresh_the_rows` compares it
/// with `PinPlaylist::probed`; rows rebuild when it advances or the order moves.
static PROBED: AtomicU64 = AtomicU64::new(0);

/// Current prober run; bumped by each `start_the_prober` (order moved). A probe thread exits at its
/// next path once `PROBE_RUN` no longer equals its captured run.
#[cfg(not(test))]
static PROBE_RUN: AtomicU64 = AtomicU64::new(0);

/// One-shot flag set by `the_camera_follows_the_walk`: the next shown file is the walk's own step
/// (`pin_walk::take_pin_pick` sets it when the path is `step.at` and neither `pin_pick` nor
/// `swap_requested` supplied it). Consumed by `refresh_the_rows` (`STEPPED.swap(false)`).
///
/// CONTRACT: with it set and `the_camera_follows_a_seek()` true, a moved `showing` row parks
/// centred only when out of sight (`the_showing_row_is_in_sight`); in sight leaves `scroll`
/// untouched. Other showing moves (named file, setting off) take `keep_the_selection_in_sight`
/// (minimal scroll only, never centre).
static STEPPED: AtomicBool = AtomicBool::new(false);

/// Band state behind its own `Mutex`. ORDER: lock order is `PIN_STATE` then `THE_PLAYLIST`, never
/// reverse (tick holds `PIN_STATE` across `set_the_hover`; `the_band_of_the_pin` drops `PIN_STATE`
/// before callers lock this; see `mark_the_row_a_menu_named`).
static THE_PLAYLIST: Lazy<Mutex<PinPlaylist>> = Lazy::new(|| Mutex::new(PinPlaylist::default()));

/// Per-row marquee state (`audio_preview::NameScroll`, same as the card's name/facts lines).
#[derive(Debug, Clone, Copy)]
struct Marquee {
    /// Row index into `PinPlaylist::rows`.
    row: usize,
    /// Travel state; released rows walk home to offset 0 instead of stopping
    /// (`NameScroll::set_engaged`).
    scroll: audio_preview::NameScroll,
    /// Last `advance` instant; cadence = `now - last` (`advance_the_marquees`).
    last: Instant,
}

/// Height drag in flight, as `press` captured it (see `press`, `drag`).
#[derive(Clone, Copy)]
struct PlaylistResize {
    edge: pin_chrome::PlaylistEdge,
    /// Press row in screen px (`screen_y`); every move is measured from this fixed origin, not
    /// incrementally (rounding would creep) and not in window coords (a top-edge drag moves the
    /// window itself, so window coords would chase it).
    from: i32,
    /// Band height in px at the press.
    height: i32,
    /// Card `pin.content` at the press; a `Top` drag carries its top/bottom by `resize.height - height`.
    content: ScreenRegion,
}

struct PinPlaylist {
    /// Rows in draw order, built from `order` (same index = same file; press positions map through
    /// `rows`/`order` alike).
    rows: Vec<pin_chrome::PlaylistRow>,
    /// File paths in draw order, parallel to `rows`.
    order: Vec<PathBuf>,
    /// The walk's order `order` was derived from, plus `shuffle`: `refresh_the_rows` compares both
    /// (with `path`/`probed`) to skip `hold_the_walk`; `display_order` only runs when they change.
    walk_order: Vec<PathBuf>,
    /// Whether `walk_order` is a shuffled walk, so `order`/`rows` draw in natural-sorted order.
    shuffle: bool,
    /// Row indices into `rows` passing the query, in draw order (`pin_chrome::playlist_shown`).
    /// Positions index `shown` (`scroll`, `first`, scrollbar, press/step positions); `showing`,
    /// `picked`, `hovered`, `named` and marquees stay row indices into `rows` (see
    /// `position_of_row`, `row_at_position`).
    shown: Vec<usize>,
    /// Search field (`text_find_field::Field`): query text/caret/selection; focus is
    /// `search_focused`. Filters `rows` by `name` only (`pin_chrome::playlist_shown`: trimmed,
    /// lowercased substring), never facts or clock.
    query: text_find_field::Field,
    /// Whether the field holds the caret; changed only by press/key/focus/blur arms, never by
    /// pointer movement (`set_the_hover`).
    search_focused: bool,
    /// File the pin showed at the last `hold_the_walk`; fast-path key in `refresh_the_rows`.
    path: Option<PathBuf>,
    /// Row index of `path` in `order` (accent stripe, one of the four marquee rows), or `None`
    /// when absent; not cleared by a query filter (`refresh_the_shown` leaves it).
    showing: Option<usize>,
    /// `PROBED` value `rows` was last built from; `hold_the_walk` rebuilds when it differs.
    probed: u64,
    /// First visible position into `shown` (a position, not a row index); whole rows only, so a
    /// row is never half shown. Clamped by callers (`keep_the_selection_in_sight`).
    scroll: usize,
    /// Row index under the pointer (`set_the_hover`), or `None`.
    hovered: Option<usize>,
    /// Row index the hand picked (press/arrows/`Home`/`End`); `play_the_pick` plays it; one of the
    /// four marquee rows.
    picked: Option<usize>,
    /// Row index a right-click named while the window menu is up (`name_the_row_a_menu_is_over`):
    /// the file the card's three hand-off rows (`Open in Default App`, `Open With...`, `Open Path`)
    /// act on (`the_file_a_menu_named`), washed `ROW_NAMED_WASH` (half `ROW_WASH`). Cleared with the
    /// menu via `forget_the_row_a_menu_named` and on a naming miss; also cleared on an order move
    /// (`hold_the_walk`) or when the query hides the row (`refresh_the_shown`). Not `picked`:
    /// right-click asks about a file without choosing it.
    named: Option<usize>,
    /// Whether the pointer's held press belongs to the band; `release` consumes it (`mem::take`).
    /// Only the arm that took the press may answer its release: a band arm answering every release
    /// in the band would swallow a card drag's release and leave capture held on the window.
    pressed: bool,
    /// Field selection drag in flight (`press` on the pill, `drag` extends via
    /// `place_caret_changed(at, true)`); wash drawn between anchor and caret only while
    /// `search_focused` (`pin_chrome::paint_search`).
    selecting: bool,
    /// Height drag in flight (`press` on an edge strip; cleared by `release`/`the_capture_was_lost`).
    resizing: Option<PlaylistResize>,
    /// Scrollbar drag grab offset in px inside the thumb (`playlist_thumb_grab`: press offset on the
    /// thumb, or thumb midpoint for a track press); cleared on release/capture loss.
    thumb: Option<i32>,
    /// Active marquees, at most one per travelled row (`hovered`, `picked`, `showing`, `named`); a
    /// released one stays until it winds home (`set_the_marquee`, `advance_the_marquees`).
    marquees: Vec<Marquee>,
    /// Pointer is in the pill's reach (`hover_at_the_band` `near`: client x in
    /// `-reach..width + reach`, local y in `field_top - reach..height + reach`) or a press hit the
    /// pill (`press`). Only animating term of `search_in_sight`; row hover still requires the band
    /// rect (`set_the_hover`).
    pointer_in_reach: bool,
    /// Caret blink (`text_find_field::CaretBlink`, same type as the find bar's); advanced only while
    /// `search_focused` (`advance_the_search_by`); restarted solid on edit/move/press/focus.
    blink: text_find_field::CaretBlink,
    /// Whether the field should be in sight: `pointer_in_reach`, `search_focused`, or a non-empty
    /// trimmed query (`retarget_the_search`).
    search_in_sight: bool,
    /// Slide share toward `search_in_sight`: `0.0` parked under the window's bottom edge..=`1.0`
    /// whole; driven by `slide_the_search_by`, snapped to `1.0` whenever `retarget_the_search` holds.
    search_slide: f32,
    /// Last slide tick instant; `advance_the_search` derives cadence from it and stores `now`.
    search_last: Instant,
}

impl Default for PinPlaylist {
    fn default() -> Self {
        Self {
            rows: Vec::new(),
            order: Vec::new(),
            walk_order: Vec::new(),
            shuffle: false,
            shown: Vec::new(),
            query: text_find_field::Field::default(),
            search_focused: false,
            path: None,
            showing: None,
            probed: 0,
            scroll: 0,
            hovered: None,
            picked: None,
            named: None,
            pressed: false,
            selecting: false,
            resizing: None,
            thumb: None,
            marquees: Vec::new(),
            // A band opens with its field parked (`search_in_sight` false, slide 0.0); pointer reach
            // or focus/typing brings it in (`retarget_the_search`).
            pointer_in_reach: false,
            blink: text_find_field::CaretBlink::default(),
            search_in_sight: false,
            search_slide: 0.0,
            search_last: Instant::now(),
        }
    }
}

impl PinPlaylist {
    /// Reconcile the band with the pin's walk/file/probe state; returns `(moved, showing_moved)`.
    ///
    /// Rows rebuild only when the display order changed (`moved`) or `probed != self.probed`,
    /// because `pin_chrome::playlist_row` costs a probe lookup + stat per row. `moved` clears
    /// scroll/hovered/picked/named/pressed/selecting/marquees; `showing` moves stripe and marquee
    /// travel without rebuilding rows. `moved` is what makes `refresh_the_rows` call
    /// `start_the_prober`. Ends by recomputing `shown` (`refresh_the_shown(true)`).
    fn hold_the_walk(
        &mut self,
        walk_order: Vec<PathBuf>,
        shuffle: bool,
        path: PathBuf,
        probed: u64,
    ) -> (bool, bool) {
        let order = display_order(&walk_order, shuffle);
        let moved = self.order != order;
        self.walk_order = walk_order;
        self.shuffle = shuffle;
        if moved {
            self.order = order;
            // A new order clears the old list's row/position state (`showing` recomputed below).
            self.scroll = 0;
            self.hovered = None;
            self.picked = None;
            self.named = None;
            self.pressed = false;
            self.selecting = false;
            self.marquees.clear();
        }

        // Unprobed rows carry extension + size only (`pin_chrome::playlist_row`); rebuild when
        // `probed` moves as the prober's readings land.
        if moved || self.probed != probed {
            self.rows = self
                .order
                .iter()
                .map(|path| pin_chrome::playlist_row(path))
                .collect();
            self.probed = probed;
        }

        let showing = self.order.iter().position(|row| *row == path);
        let showing_moved = showing != self.showing;
        self.showing = showing;
        self.path = Some(path);

        // Positions are recomputed from the new rows: `refresh_the_shown` drops `hovered`/`picked`/
        // `named`/marquees not in `shown` (keeping `scroll` clamped); `showing` stays a row index even
        // if the query hides it.
        self.refresh_the_shown(true);
        (moved, showing_moved)
    }

    /// Recompute `shown` from `rows` + `query` (`pin_chrome::playlist_shown`; only caller of the
    /// filter) and drop `hovered`/`picked`/`named`/marquees not in `shown`; `showing` is not
    /// filtered.
    ///
    /// Scroll: `keep_the_scroll` true (`hold_the_walk`) keeps `scroll` clamped to
    /// `shown.len().saturating_sub(1)`; false (query edit, `toggle` open/close) resets `scroll` to 0
    /// (first position the new query leaves).
    fn refresh_the_shown(&mut self, keep_the_scroll: bool) {
        self.shown = pin_chrome::playlist_shown(&self.rows, self.query.text());

        let held = |row: Option<usize>| row.filter(|row| self.shown.contains(row));
        self.hovered = held(self.hovered);
        self.picked = held(self.picked);
        self.named = held(self.named);
        self.marquees
            .retain(|marquee| self.shown.contains(&marquee.row));

        self.scroll = if keep_the_scroll {
            self.scroll.min(self.shown.len().saturating_sub(1))
        } else {
            0
        };
    }

    /// Advance `search_slide` one tick by `cadence`; answers whether it changed. CONTRACT: a full
    /// `0.0..=1.0` traverse takes `SEARCH_SLIDE_MS` (200 ms) regardless of tick rate; when the step
    /// covers the remaining distance it snaps exactly to the target (`0.0` or `1.0`), so a parked
    /// field stops animating. Cadence is passed in (not read from a clock) so tests can assert
    /// intermediate positions; `advance_the_search` supplies the loop cadence.
    fn slide_the_search_by(&mut self, cadence: std::time::Duration) -> bool {
        let step = cadence.as_secs_f32() / (SEARCH_SLIDE_MS as f32 / 1000.0).max(f32::EPSILON);
        let target = if self.search_in_sight { 1.0 } else { 0.0 };
        let before = self.search_slide;
        let distance = target - before;

        self.search_slide = if step >= distance.abs() {
            target
        } else {
            before + distance.signum() * step
        };

        // At rest (slide == target) returns false so a parked field stops asking for repaints.
        before != self.search_slide
    }

    /// Field tick: `slide_the_search_by(cadence)` plus caret blink advance while `search_focused`
    /// (`blink.advance(Instant::now(), text_find::caret_blink())`); true iff either changed.
    /// Blink is gated on focus because an unfocused field draws no caret, so blinking it would
    /// repaint for nothing (`CaretBlink`).
    fn advance_the_search_by(&mut self, cadence: std::time::Duration) -> bool {
        let slid = self.slide_the_search_by(cadence);
        let blinked = self.search_focused
            && self
                .blink
                .advance(std::time::Instant::now(), text_find::caret_blink());

        slid || blinked
    }

    /// Scroll so `showing` then `picked` (row indices, in that order) are inside the `visible`-row
    /// window (`scroll_that_shows`), then clamp `scroll` to
    /// `playlist_scroll_max(shown.len(), visible)`. Never changes `picked`/`showing`; query-hidden
    /// rows are skipped (`position_of_row`). WHY: a pick made off the bottom of the band must not
    /// scroll out of sight.
    fn keep_the_selection_in_sight(&mut self, visible: usize) {
        for row in [self.showing, self.picked].into_iter().flatten() {
            if let Some(position) = self.position_of_row(row) {
                self.scroll = self.scroll_that_shows(position, visible);
            }
        }

        self.scroll = self
            .scroll
            .min(pin_chrome::playlist_scroll_max(self.shown.len(), visible));
    }

    /// Whether the showing row is already in the `visible`-row window at `self.scroll`: `true` when
    /// `showing` is `None` or hidden by the query, else the position lies in
    /// `scroll..scroll + visible.max(1)`. Lets a camera-followed walk step skip
    /// `park_the_showing_row` (`STEPPED`).
    fn the_showing_row_is_in_sight(&self, visible: usize) -> bool {
        let Some(position) = self.showing.and_then(|row| self.position_of_row(row)) else {
            return true;
        };

        position >= self.scroll && position < self.scroll + visible.max(1)
    }

    /// Centre the showing row (`the_row_a_band_opens_on`); no-op when `showing` is `None` or hidden
    /// by the query. Called on order move, band open, and a camera-followed walk step whose row is
    /// out of sight (`refresh_the_rows`); other state is unchanged.
    fn park_the_showing_row(&mut self, visible: usize) {
        let Some(showing) = self.showing.and_then(|row| self.position_of_row(row)) else {
            return;
        };

        self.scroll = the_row_a_band_opens_on(self.shown.len(), showing, visible);
    }

    /// Apply one field edit (`text_find_field::Field`): if the text changed, re-filter
    /// (`refresh_the_shown(false)` resets scroll), re-target the slide, restart the blink solid
    /// (`CaretBlink::restart`), and mark the band dirty (`the_box_has_moved`). No-op when text is
    /// unchanged. Single place edits pass through so filter, paint and keys agree.
    fn edit_the_query(&mut self, edit: impl FnOnce(&mut text_find_field::Field)) {
        let before = self.query.text().to_string();
        edit(&mut self.query);
        if self.query.text() == before {
            return;
        }

        self.refresh_the_shown(false);
        // A non-empty query keeps the pill in sight whole (`retarget_the_search`): re-run it here
        // because the pointer may have left while the hand kept typing. Blink restarts solid on any
        // text change.
        self.retarget_the_search();
        self.blink.restart(Instant::now(), text_find::caret_blink());
        the_box_has_moved();
    }

    /// Clear the query (`edit_the_query`): whole list again, scroll 0. Callers: `Esc` in
    /// `key_while_the_search_has_focus`; clear × in `press`.
    fn clear_the_query(&mut self) {
        self.edit_the_query(|query| query.clear());
    }

    /// Drop field focus (`search_focused`/`selecting` false) and collapse the selection onto the
    /// caret (`place_caret(caret, false)`), keeping the query text; re-runs `retarget_the_search`.
    /// Callers: `Esc`/`Enter` in `key_while_the_search_has_focus`, band `press` outside the pill,
    /// `blur_the_search` (pin press outside the band or desktop press elsewhere). WHY collapse
    /// selection: the wash is drawn only while focused (`pin_chrome::paint_search`), so a hidden
    /// selection left alive would surprise a later Backspace.
    fn let_the_field_go(&mut self) {
        self.search_focused = false;
        self.selecting = false;
        let caret = self.query.caret();
        self.query.place_caret(caret, false);
        self.retarget_the_search();
    }

    /// Position of row index `row` in `shown`, or `None` when the query hides it.
    fn position_of_row(&self, row: usize) -> Option<usize> {
        self.shown.iter().position(|shown| *shown == row)
    }

    /// Row index at position `position` in `shown`, or `None` past the end.
    fn row_at_position(&self, position: usize) -> Option<usize> {
        self.shown.get(position).copied()
    }

    /// Snapshot of the search pill for paint (`pin_chrome::PlaylistSearch`): query text, caret,
    /// selection, caller-supplied `focused` (`paint_the_band` passes `search_focused`), blink `lit`,
    /// and `slide`.
    fn the_search(&self, focused: bool) -> pin_chrome::PlaylistSearch<'_> {
        pin_chrome::PlaylistSearch {
            text: self.query.text(),
            caret: self.query.caret(),
            selection: self.query.selection(),
            focused,
            caret_lit: self.blink.lit(),
            slide: self.search_slide,
        }
    }

    /// Recompute `search_in_sight` and snap `search_slide` when held: held means
    /// `search_focused` or a non-empty trimmed query; `search_in_sight` is
    /// `pointer_in_reach || held`; held snaps `search_slide = 1.0` (whole, no animation).
    ///
    /// Only `pointer_in_reach` animates via `slide_the_search_by`. A whitespace-only query counts
    /// as empty; neither query nor text is cleared to park the pill (`pin_chrome::paint_search`).
    fn retarget_the_search(&mut self) {
        let held = self.search_focused || !self.query.text().trim().is_empty();
        self.search_in_sight = self.pointer_in_reach || held;
        if held {
            self.search_slide = 1.0;
        }
    }

    /// Minimal `scroll` that puts `position` (into `shown`) inside the `visible`-row window
    /// (`visible.max(1)`): `position`, `position + 1 - visible`, or unchanged `self.scroll`. Not
    /// clamped to `playlist_scroll_max`; `keep_the_selection_in_sight` clamps after.
    fn scroll_that_shows(&self, position: usize, visible: usize) -> usize {
        let visible = visible.max(1);
        let scroll = self.scroll;

        if position < scroll {
            position
        } else if position >= scroll + visible {
            position + 1 - visible
        } else {
            scroll
        }
    }

    /// Sync `marquees` with the four travelled rows: `hovered`, `picked`, `showing`, `named`.
    /// Existing marquees get `set_engaged` (released ones walk home via `advance_the_marquees`);
    /// newly travelled rows get `pin_chrome::name_travel` (measured once) and a
    /// `NameScroll::fitted` over `layout.name_right - layout.text_left`. A released marquee is
    /// dropped only once `NameScroll::moves()` is false (`advance_the_marquees`); a query filter
    /// drops hidden rows' marquees immediately (`refresh_the_shown`).
    fn set_the_marquee(&mut self, layout: &pin_chrome::PlaylistLayout, scale: f32) {
        let travelling = [self.hovered, self.picked, self.showing, self.named];
        let room = layout.name_right - layout.text_left;
        let now = Instant::now();

        for marquee in &mut self.marquees {
            marquee
                .scroll
                .set_engaged(travelling.contains(&Some(marquee.row)));
        }

        for row in travelling.into_iter().flatten() {
            if self.marquees.iter().any(|marquee| marquee.row == row) {
                continue;
            }
            let Some((travel, advance)) = self
                .rows
                .get(row)
                .and_then(|row| pin_chrome::name_travel(&row.name, room, scale))
            else {
                continue;
            };

            self.marquees.push(Marquee {
                row,
                // `fitted` derives travel = want - room, so pass the full run width (travel + room).
                scroll: audio_preview::NameScroll::fitted(travel + room, room, advance),
                last: now,
            });
        }
    }

    /// `(row_index, offset_px)` for marquee rows currently in `shown`, including released rows
    /// still winding home (`PlaylistBand::scrolled`); empty with no marquee.
    fn scrolled(&self) -> Vec<(usize, i32)> {
        self.marquees
            .iter()
            .filter(|marquee| self.shown.contains(&marquee.row))
            .map(|marquee| (marquee.row, marquee.scroll.offset()))
            .collect()
    }
}

/// Band draw order from the walk's order: unchanged when the walk steps linearly (folder order),
/// natural-sorted by `pin_navigation::natural_cmp` (`file_name`, case-insensitive numeric-aware)
/// when `shuffle`.
///
/// Only the band unshuffles: `PinStep::order` stays the shuffled permutation `Next`/`Previous`/
/// end-of-file step along, while the band lists the same files A-Z (`pin_walk::PinStep::order`).
fn display_order(walk_order: &[PathBuf], shuffle: bool) -> Vec<PathBuf> {
    let mut order = walk_order.to_vec();

    if shuffle {
        order.sort_by(|a, b| super::pin_navigation::natural_cmp(a, b));
    }

    order
}

/// Scroll position centring `showing` (position in `shown`) in a `visible`-row band of `rows`
/// total positions: `showing.saturating_sub(visible / 2).min(playlist_scroll_max(rows, visible))`.
/// Clamps at both ends (first half pins scroll 0; last half pins max). Used by
/// `PinPlaylist::park_the_showing_row`.
pub(super) fn the_row_a_band_opens_on(rows: usize, showing: usize, visible: usize) -> usize {
    showing
        .saturating_sub(visible / 2)
        .min(pin_chrome::playlist_scroll_max(rows, visible))
}

/// Set `STEPPED`: the next shown file is the walk's own step (`pin_walk::take_pin_pick` calls this
/// when not `awaiting`, the taken path equals the walk's `step.at`, and neither `pin_pick` nor
/// `swap_requested` supplied it; a held pick rides the walk). Named/listing picks never set it.
/// Consumed by `refresh_the_rows`.
pub(super) fn the_camera_follows_the_walk() {
    STEPPED.store(true, Ordering::Release);
}

/// `Preview Settings → Audio → Pin Mode → Playlist → Camera Follows on Seek` (default true,
/// `DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS`). Read under `CONFIG` only when a reconcile consumed
/// `STEPPED` (`refresh_the_rows` `&&` short-circuit); default on a poisoned lock.
fn the_camera_follows_a_seek() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_mode_audio_camera_follows)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS)
}

/// `Preview Settings → Audio → Pin Mode → Playlist → Always Open Playlist` (default false,
/// `DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN`): whether `open_for_the_card` opens the band on a
/// sound pin take-up. Default on a poisoned `CONFIG` lock.
fn the_band_is_asked_for() -> bool {
    CONFIG
        .lock()
        .map(|config| config.pin_mode_audio_playlist_always_open)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN)
}

/// Open the band on a sound-card pin take-up when `Always Open Playlist` asks and no band is up
/// (`the_band_is_asked_for` && `!the_band_is_open` && `pin_shows_an_audio_card`); otherwise no-op.
/// An already-up band is the hand's (same height/scroll). Caller: `pin_window::install` under
/// `PIN_STATE`; opens through `toggle` (height: `HEIGHT` or `DEFAULT_SHARE_OF_THE_DISPLAY` of the
/// work area, snapped to rows and clamped between the `TWO_ROWS` floor and `MOST_OF_THE_DISPLAY`
/// ceiling).
pub(super) fn open_for_the_card(pin: &PinnedPreview) {
    if !the_band_is_asked_for() || the_band_is_open() || !pin_shows_an_audio_card(pin) {
        return;
    }

    toggle(pin);
}

/// Band geometry in window coords for `pin`: `Some((band_top_row, height_px))`, or `None` when
/// `playlist_band_height(pin)` is 0 (band down or not a sound card).
///
/// Asked of the pin because `PinnedPreview::window_box` adds `playlist_rows(pin)` under the same
/// condition, so box and band cannot disagree.
pub(super) fn pin_playlist_band(pin: &PinnedPreview) -> Option<(i32, i32)> {
    let height = playlist_band_height(pin);
    if height <= 0 {
        return None;
    }

    let (_, top, _, bottom) = pinned_window_box_of(
        pin.content,
        pin.dpi,
        pin.transport_bar,
        pin.overlay,
        pin.caption,
    );

    // UNIT: `pinned_window_box_of` returns the card's screen box (band excluded); `bottom - top` is
    // the band's top row in window coords. Screen-origin `top` would put band rows out of window
    // coordinates for presses/hover/hit-tests; `pin_playlist_keep_alive_try` adds
    // `window_box().top` back for the wheel hook's screen region.
    Some((bottom - top, height))
}

/// Band height in window rows (`playlist_band_height(pin).max(0)`): added below the card by
/// `PinnedPreview::window_box`, subtracted from the media band by `pinned_band_rows`.
pub(super) fn playlist_rows(pin: &PinnedPreview) -> i32 {
    playlist_band_height(pin).max(0)
}

/// Band height in physical px: 0 when `OPEN` is false or `pin` is not an audio card, else
/// `HEIGHT.load().max(0)`. Atomic only (no lock, no `work_area_at`).
pub(super) fn playlist_band_height(pin: &PinnedPreview) -> i32 {
    if !OPEN.load(Ordering::Acquire) || !pin_shows_an_audio_card(pin) {
        return 0;
    }

    HEIGHT.load(Ordering::Acquire).max(0)
}

/// `OPEN` load; the one band question a tick with nothing pinned pays (`the_tick_is_owed_a_repaint`
/// early return).
pub(super) fn the_band_is_open() -> bool {
    OPEN.load(Ordering::Acquire)
}

/// `OPEN` for `pin_navigation::nav_mode_for` (`pin_walk::answer_pin_job` -> `list_for`): only the
/// `Audio` anchor switches to `PinNavFileTypes::Category` while open; Image/Video/other anchors
/// ignore the flag.
pub(super) fn playlist_band_is_open() -> bool {
    OPEN.load(Ordering::Acquire)
}

/// Flip `OPEN` and settle the band box. Callers (both under `PIN_STATE`):
/// `pin_menu::card_menu_press` (Playlist row) and `open_for_the_card` (take-up).
///
/// Opening: work area from `work_area_at(pin.content center)`; `floor` =
/// `snapped(row_height * TWO_ROWS)`, `ceiling` = `snapped(room * MOST_OF_THE_DISPLAY).max(floor)`
/// stored in `CEILING`; `HEIGHT` = snapped `remembered` (> 0) or
/// `room * DEFAULT_SHARE_OF_THE_DISPLAY`, clamped `floor..=ceiling`; resets search state to parked
/// and parks the showing row. Closing: clears search focus/selection/query and
/// `refresh_the_shown(false)` (scroll 0); `HEIGHT`, `picked`, `hovered`, `named` persist. Neither
/// moves nor draws the window here: the next `render_layered_preview` paints the new
/// `PinnedPreview::window_box` height via `UpdateLayeredWindow`
/// (`paint.rs::render_pinned_preview_at`).
pub(super) fn toggle(pin: &PinnedPreview) {
    let open = !OPEN.load(Ordering::Acquire);
    OPEN.store(open, Ordering::Release);
    // ORDER: `the_box_has_moved` sets `DIRTY` and wakes the loop before any return, so both opening
    // and closing owe the repaint whose `UpdateLayeredWindow` applies the new window height.
    the_box_has_moved();

    // The band narrows a sound's walk to the folder's sounds (`Category`) and restores the setting's
    // order when put down, so ask the walk again (`PinWalkAgain` -> `ask_the_walk_again`) as a
    // message: `PIN_STATE` is held here (menu/take-up caller) and the ask re-locks it.
    send_preview(PreviewMessage::PinWalkAgain);

    if !open {
        // Closing drops only search state (focus/selecting/query) and resets scroll via
        // `refresh_the_shown(false)`; `HEIGHT`, `picked`/`hovered`/`named` and marquees persist
        // until the walk order changes (`hold_the_walk` clears row state).
        if let Ok(mut playlist) = THE_PLAYLIST.lock() {
            playlist.search_focused = false;
            playlist.selecting = false;
            playlist.query.clear();
            playlist.refresh_the_shown(false);
        }
        return;
    }

    let bounds = work_area_at(
        (pin.content.0 + pin.content.2) / 2,
        (pin.content.1 + pin.content.3) / 2,
    );
    let room = (bounds.bottom - bounds.top).max(1);
    let scale = pin.dpi as f32 / 96.0;
    // UNIT: heights snap to whole rows (`pin_chrome::snapped_playlist_height`) so the band bottom
    // is a row bottom; the search pill floats over the last rows instead of reserving a strip.
    let floor = pin_chrome::snapped_playlist_height(
        pin_chrome::playlist_row_height(scale) * TWO_ROWS,
        scale,
    );
    let ceiling =
        pin_chrome::snapped_playlist_height((room as f32 * MOST_OF_THE_DISPLAY) as i32, scale)
            .max(floor);

    let chosen = match HEIGHT.load(Ordering::Acquire) {
        remembered if remembered > 0 => remembered,
        _ => (room as f32 * DEFAULT_SHARE_OF_THE_DISPLAY) as i32,
    };

    HEIGHT.store(
        pin_chrome::snapped_playlist_height(chosen, scale).clamp(floor, ceiling),
        Ordering::Release,
    );
    CEILING.store(ceiling, Ordering::Release);

    // A band opens with the field parked: clear focus/selection/query/`pointer_in_reach`/slide and
    // re-filter (`refresh_the_shown(false)` -> scroll 0). The pointer over the band re-arms
    // `pointer_in_reach` on the next hover tick (`hover_at_the_band` -> `retarget_the_search`).
    if let Ok(mut playlist) = THE_PLAYLIST.lock() {
        playlist.search_focused = false;
        playlist.selecting = false;
        playlist.query.clear();
        playlist.pointer_in_reach = false;
        playlist.search_in_sight = false;
        playlist.search_slide = 0.0;
        playlist.search_last = Instant::now();
        playlist.refresh_the_shown(false);

        // Open on the showing row wherever the previous scroll stood (`park_the_showing_row`).
        let (width, _) = pin.window_size();
        let visible = pin_chrome::playlist_layout(
            width,
            playlist_band_height(pin),
            pin.dpi as f32 / 96.0,
            playlist.shown.len(),
        )
        .visible
        .max(0) as usize;
        playlist.park_the_showing_row(visible);
    }
}

/// Mark the band dirty (`DIRTY`) and wake the preview loop (`wake_preview_loop`): one flag, one
/// paint. Callers: `toggle`, `PinPlaylist::edit_the_query`, `step_the_pick_between`. No move or
/// draw here; the next `render_layered_preview` applies the new `PinnedPreview::window_box` height
/// (taller or shorter) via `UpdateLayeredWindow`.
pub(super) fn the_box_has_moved() {
    DIRTY.store(true, Ordering::Release);
    wake_preview_loop();
}

/// Band geometry in window coords for the current pin: `Some((top, height, width, scale))`, or
/// `None` with no pin/band (`pin_playlist_band`). UNIT: physical px; `scale = dpi / 96.0`.
///
/// ORDER: takes `PIN_STATE` and drops it before returning so callers may then lock
/// `THE_PLAYLIST`; `PIN_STATE` -> `THE_PLAYLIST` is the only allowed nesting (tick holds
/// `PIN_STATE` across `set_the_hover`); never call this while holding `THE_PLAYLIST` (deadlock; see
/// `mark_the_row_a_menu_named`).
fn the_band_of_the_pin() -> Option<(i32, i32, i32, f32)> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    let (top, height) = pin_playlist_band(pin)?;
    let (width, _) = pin.window_size();

    Some((top, height, width, pin.dpi as f32 / 96.0))
}

/// Last `crate::app::seam::presses_elsewhere()` count consumed by `the_tick_is_owed_a_repaint`; a
/// newer count while `search_has_focus()` calls `blur_the_search`.
static PRESSES_GREETED: AtomicU64 = AtomicU64::new(0);

/// Tick work for the band; returns whether the pinned window owes a repaint. Uses `|` not `||`:
/// every poll runs and all changes collapse into one paint answer.
///
/// Closed band: drains `PIN_PLAYLIST_DELTA` and returns `DIRTY.swap(false)` (toggle-close shrink
/// still owes its paint). Open band: `DIRTY` | `refresh_the_rows()` | `step_the_notches` for a
/// non-zero delta | `blur_the_search` when `presses_elsewhere` advanced and `search_has_focus()` |
/// `advance_the_marquees()` | `advance_the_search()`.
pub(super) fn the_tick_is_owed_a_repaint() -> bool {
    if !the_band_is_open() {
        // A notch for a now-closed band is read and discarded.
        let _ = crate::app::seam::take_pin_playlist_delta();
        // The close's `the_box_has_moved` set `DIRTY`; answer it so the next paint shrinks the window
        // back to card-only rows.
        return DIRTY.swap(false, Ordering::AcqRel);
    }

    let mut owed = DIRTY.swap(false, Ordering::AcqRel) | refresh_the_rows();

    let notches = crate::app::seam::take_pin_playlist_delta();
    if notches != 0 {
        owed |= step_the_notches(notches);
    }

    // A pin takes no activation, so presses on other windows never arrive as messages; the hook
    // counts them (`seam::presses_elsewhere`). A press (not pointer motion) blurs a focused field
    // (`blur_the_search` -> `let_the_field_go`). The count is consumed every tick even unfocused so
    // an old press is not news when focus later arrives.
    let presses = crate::app::seam::presses_elsewhere();
    let seen = PRESSES_GREETED.swap(presses, Ordering::AcqRel);
    if presses != seen && search_has_focus() {
        owed |= blur_the_search();
    }

    owed | advance_the_marquees() | advance_the_search()
}

/// Reconcile `THE_PLAYLIST` with the pin's walk/path/`PROBED`; returns true iff a reconcile ran
/// (state differed), false when unchanged, no pin, or a lock failed.
///
/// Clones the walk order and compares `(walk_order, shuffle, path, probed)` under `PIN_STATE` then
/// `THE_PLAYLIST`; on mismatch drops both, re-locks `THE_PLAYLIST`, runs `hold_the_walk` (and
/// `start_the_prober` when the order moved), then parks/keeps scroll in sight and refreshes
/// marquees when `showing` moved.
///
/// ORDER: must not be called with `PIN_STATE` held (it calls `pin_state()`); the menu row's caller
/// `pin_menu::card_menu_press` calls it after `with_pin` drops the guard (`toggle` never calls it).
pub(super) fn refresh_the_rows() -> bool {
    let probed = PROBED.load(Ordering::Acquire);
    let (walk_order, shuffle, path) = {
        let Some(pinned) = pin_state() else {
            return false;
        };
        let Some(pin) = pinned.pin() else {
            return false;
        };

        // No walk -> single file -> one row. A shuffled walk's `order` is the step permutation
        // (`Next`/`Previous`/end); the band draws the same files in natural order (`display_order`).
        let walk = pinned.walk().filter(|walk| !walk.order.is_empty());
        let walk_order: Vec<PathBuf> = walk
            .map(|walk| walk.order.clone())
            .unwrap_or_else(|| vec![pin.path.clone()]);
        let shuffle = walk.is_some_and(|walk| walk.shuffle);

        let Ok(playlist) = THE_PLAYLIST.lock() else {
            return false;
        };
        if playlist.walk_order == walk_order
            && playlist.shuffle == shuffle
            && playlist.path.as_deref() == Some(pin.path.as_path())
            && playlist.probed == probed
        {
            return false;
        }

        (walk_order, shuffle, pin.path.clone())
    };

    let (moved, showing_moved) = match THE_PLAYLIST.lock() {
        Ok(mut playlist) => playlist.hold_the_walk(walk_order, shuffle, path, probed),
        Err(_) => return false,
    };
    if moved {
        start_the_prober();
    }

    // Scroll policy after reconcile:
    // - `moved` (order changed / band just opened): centre the showing row.
    // - `showing_moved && stepped` (`STEPPED` + Camera Follows on Seek): centre only if the showing
    //   row is out of sight (`the_showing_row_is_in_sight`); in sight leaves scroll untouched.
    // - Otherwise (hand/listing-named file, facts landing, setting off): `keep_the_selection_in_sight`
    //   -- minimal scroll to keep showing/picked visible, never centre. `STEPPED` is consumed by the
    //   swap even when the setting is off.
    let stepped = STEPPED.swap(false, Ordering::AcqRel) && the_camera_follows_a_seek();
    if let Some((_, height, width, scale)) = the_band_of_the_pin() {
        if let Ok(mut playlist) = THE_PLAYLIST.lock() {
            let visible = pin_chrome::playlist_layout(width, height, scale, playlist.shown.len())
                .visible
                .max(0) as usize;
            if moved {
                playlist.park_the_showing_row(visible);
            } else if showing_moved && stepped {
                if !playlist.the_showing_row_is_in_sight(visible) {
                    playlist.park_the_showing_row(visible);
                }
            } else {
                playlist.keep_the_selection_in_sight(visible);
            }
        }
    }

    // Showing moved: refresh marquees now so the new showing row starts travelling and the old one
    // winds home, without waiting for a pointer move (`set_the_marquee`).
    if showing_moved {
        if let Some((_, height, width, scale)) = the_band_of_the_pin() {
            if let Ok(mut playlist) = THE_PLAYLIST.lock() {
                let layout =
                    pin_chrome::playlist_layout(width, height, scale, playlist.shown.len());
                playlist.set_the_marquee(&layout, scale);
            }
        }
    }

    true
}

/// Probe missing row facts on a background thread (`pin-playlist-probe`): `audio_track::ask` per
/// path in a snapshot of `playlist.order`; each success bumps `PROBED`, sets `DIRTY`, wakes the
/// loop. Rows draw without probed facts until then.
///
/// `PROBE_RUN` is bumped per run; the thread returns at its next path when superseded (order moved).
#[cfg(not(test))]
fn start_the_prober() {
    use crate::readers::audio_track;

    let run = PROBE_RUN.fetch_add(1, Ordering::AcqRel) + 1;
    let order = match THE_PLAYLIST.lock() {
        Ok(playlist) => playlist.order.clone(),
        Err(_) => return,
    };

    let _ = std::thread::Builder::new()
        .name("pin-playlist-probe".to_string())
        .spawn(move || {
            for path in order {
                if PROBE_RUN.load(Ordering::Acquire) != run {
                    return;
                }

                // `audio_track::ask` answers run-memo/disk hits without probing; `None` = unreadable
                // file, skipped this sweep (not retried in a loop; next sweep is the next order move).
                if audio_track::ask(&path, || audio_engine::probe_audio_track_briefly(&path))
                    .is_none()
                {
                    continue;
                }

                PROBED.fetch_add(1, Ordering::AcqRel);
                DIRTY.store(true, Ordering::Release);
                wake_preview_loop();
            }
        });
}

/// Test stub: no prober thread; tests supply row facts directly.
#[cfg(test)]
fn start_the_prober() {}

/// Step wheel delta `notches` by whole rows (`PLAYLIST_WHEEL_ROWS` per `WHEEL_DELTA`), clamped to
/// `0..=playlist_scroll_max`; answers whether `scroll` changed. False with no band or poisoned lock.
/// UNIT: `notches` is raw wheel delta (120 = one notch; positive = up = toward the first row).
fn step_the_notches(notches: i32) -> bool {
    let Some((_, height, width, scale)) = the_band_of_the_pin() else {
        return false;
    };
    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return false;
    };

    let layout = pin_chrome::playlist_layout(width, height, scale, playlist.shown.len());
    let rows = (notches * pin_chrome::PLAYLIST_WHEEL_ROWS) / WHEEL_DELTA;
    let max = pin_chrome::playlist_scroll_max(playlist.shown.len(), layout.visible.max(0) as usize);
    // Positive delta scrolls toward the first row (`seam::take_pin_playlist_delta` contract).
    let scrolled = (playlist.scroll as i32 - rows).clamp(0, max as i32) as usize;

    let moved = scrolled != playlist.scroll;
    playlist.scroll = scrolled;
    moved
}

/// `Up`/`Down` over an audio band: step `picked` by `direction` (±1) inside `shown`, clamped at
/// both ends (no wrap), scrolling to keep it visible (`step_the_pick_between`). The highlight is
/// the same `picked` a press writes.
///
/// CONTRACT: true whenever the band is up (key consumed, never walks the pinned file); false only
/// with no band (`pin_geometry::pin_command_request`).
pub(super) fn step_the_pick(direction: i32) -> bool {
    step_the_pick_between(direction, false)
}

/// `Home`/`End` (`PageTop`/`PageBottom`) over an audio band: jump `picked` to the first/last
/// position of `shown` (`playlist_step_pick` with `to_the_end`), scrolling it into sight.
///
/// CONTRACT: false with no band so `pin_geometry::pin_command_request` falls through to
/// `jump_pinned_file` (folder start/end); true with a band (key consumed).
pub(super) fn jump_the_pick(to_the_end: bool) -> bool {
    step_the_pick_between(if to_the_end { 1 } else { -1 }, true)
}

/// Shared body of `step_the_pick` (`to_the_end == false`) and `jump_the_pick` (true):
/// `pin_chrome::playlist_step_pick` works in positions of `shown`, so `picked`/`showing`/`scroll`
/// are mapped there, then the landed position becomes a row index (`row_at_position`) for `picked`
/// while `scroll` stays a position. Refreshes marquees and, when `(picked, scroll)` changed, calls
/// `the_box_has_moved`.
///
/// CONTRACT: false only with no band; true with a band even on an empty list or poisoned
/// `THE_PLAYLIST` lock (key consumed). UNIT: `direction` is ±1; `to_the_end` picks last when
/// `direction >= 0`, else first (`pin_chrome::playlist_step_pick`).
fn step_the_pick_between(direction: i32, to_the_end: bool) -> bool {
    let Some((_, height, width, scale)) = the_band_of_the_pin() else {
        return false;
    };
    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return true;
    };

    let layout = pin_chrome::playlist_layout(width, height, scale, playlist.shown.len());
    // `playlist_step_pick` counts positions in `shown`; `picked` is stored as a row index, `scroll`
    // stays a position; the query filter renumbers neither.
    let Some((position, scroll)) = pin_chrome::playlist_step_pick(
        playlist
            .picked
            .and_then(|row| playlist.position_of_row(row)),
        playlist
            .showing
            .and_then(|row| playlist.position_of_row(row)),
        playlist.scroll,
        playlist.shown.len(),
        layout.visible.max(0) as usize,
        direction,
        to_the_end,
    ) else {
        return true;
    };
    let Some(picked) = playlist.row_at_position(position) else {
        return true;
    };

    let moved = (playlist.picked, playlist.scroll) != (Some(picked), scroll);
    playlist.picked = Some(picked);
    playlist.scroll = scroll;
    playlist.set_the_marquee(&layout, scale);

    if moved {
        // Only a changed `(picked, scroll)` owes a repaint (`the_box_has_moved` sets `DIRTY` + wakes).
        the_box_has_moved();
    }
    true
}

/// Show the picked row's file in the pinned window: the `PinCommand::PlayRow` (`Return`) handler
/// (see `pin_geometry::pin_command_request`).
///
/// CONTRACT: answers whether the band took the key — false with no band, no pick, or a pick outside
/// `order`; `PlayRow` then falls through to `pin_walk::open_the_pinned_file` only where a plain
/// `Return` is the open key (`pin_open_includes_plain_enter`), else no-op. Reads `picked` only, never
/// `hovered`.
pub(super) fn play_the_pick() -> bool {
    // No band: the key is not the band's, whatever stale pick the state still holds.
    if the_band_of_the_pin().is_none() {
        return false;
    }

    let picked = match THE_PLAYLIST.lock() {
        Ok(playlist) => playlist
            .picked
            .and_then(|index| playlist.order.get(index).cloned()),
        Err(_) => None,
    };

    // ORDER: `THE_PLAYLIST` is released before `show_pinned_file` (same as a double press on a row):
    // showing a file sends `PreviewMessage::PinUpdate`, and the loop's own tick re-locks the playlist.
    let Some(path) = picked else {
        return false;
    };

    show_pinned_file(&path);
    true
}

/// Test probe: `(hovered, picked, scroll)`; `hovered`/`picked` are row indices into `order`/`rows`,
/// `scroll` is a position into `shown`.
#[cfg(test)]
pub(super) fn the_band_in_hand() -> Option<(Option<usize>, Option<usize>, usize)> {
    let playlist = THE_PLAYLIST.lock().ok()?;
    Some((playlist.hovered, playlist.picked, playlist.scroll))
}

/// Test probe: `(query text, search_focused)` — the field's text and whether it holds the caret.
#[cfg(test)]
pub(super) fn the_query_in_hand() -> Option<(String, bool)> {
    let playlist = THE_PLAYLIST.lock().ok()?;
    Some((playlist.query.text().to_string(), playlist.search_focused))
}

/// Test probe: selected query byte range `(start, end)`, or `None` when collapsed
/// (`text_find_field::Field::selection`).
#[cfg(test)]
pub(super) fn the_selection_in_hand() -> Option<(usize, usize)> {
    THE_PLAYLIST.lock().ok()?.query.selection()
}

/// Test probe: `shown` — row indices the query lets through, in draw order.
#[cfg(test)]
pub(super) fn the_rows_in_sight() -> Vec<usize> {
    THE_PLAYLIST
        .lock()
        .map(|playlist| playlist.shown.clone())
        .unwrap_or_default()
}

/// Whether the band's search field holds the caret; published once a tick to the hook
/// (`crate::app::seam::publish_playlist_search_up`, from `src/ui/preview_window/event_loop.rs`).
pub(super) fn search_has_focus() -> bool {
    THE_PLAYLIST
        .lock()
        .map(|playlist| playlist.search_focused)
        .unwrap_or(false)
}

/// Release the caret from the band's search field while keeping the query applied; answers whether
/// the field was focused (the caller owes a repaint for it).
///
/// Callers: `pin_input::pinned_press_on` (a pin press the band did not take) and
/// `the_tick_is_owed_a_repaint` (when `crate::app::seam::presses_elsewhere` moves). INVARIANT: only a
/// press reaches here — a pointer leaving the field never drops the caret (`set_the_hover`).
pub(super) fn blur_the_search() -> bool {
    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return false;
    };

    let held = playlist.search_focused;
    // `let_the_field_go` clears focus/selection and re-runs `retarget_the_search`: with no pointer and no
    // query left, the slide target turns false here.
    playlist.let_the_field_go();

    held
}

/// Test helper: band layout for the current band geometry and `shown.len()`; `None` with no band.
#[cfg(test)]
fn the_field_layout() -> Option<pin_chrome::PlaylistLayout> {
    let (_, height, width, scale) = the_band_of_the_pin()?;
    let rows = THE_PLAYLIST
        .lock()
        .map(|playlist| playlist.shown.len())
        .unwrap_or_default();

    Some(pin_chrome::playlist_layout(width, height, scale, rows))
}

/// Test probe: query columns `(layout.search_text_left, layout.search_text_right)`; band x is window
/// x (the band spans the full window width), and presses map x to a query index through
/// `pin_chrome::search_index_at`.
#[cfg(test)]
pub(super) fn the_field_text_columns() -> Option<(i32, i32)> {
    let layout = the_field_layout()?;

    Some((layout.search_text_left, layout.search_text_right))
}

/// Test probe: clear × mark columns `(layout.search_close_left, layout.search_close_right)`; its hit
/// zone widens to `search_right` (`pin_chrome::search_close_holds`).
#[cfg(test)]
pub(super) fn the_clear_button_columns() -> Option<(i32, i32)> {
    let layout = the_field_layout()?;

    Some((layout.search_close_left, layout.search_close_right))
}

/// Test probe: pill rows in window coordinates `(top + search_top, top + search_bottom)`; must not
/// move under a query or a drag.
#[cfg(test)]
pub(super) fn the_field_rows() -> Option<(i32, i32)> {
    let (top, height, width, scale) = the_band_of_the_pin()?;
    let rows = THE_PLAYLIST
        .lock()
        .map(|playlist| playlist.shown.len())
        .unwrap_or_default();
    let layout = pin_chrome::playlist_layout(width, height, scale, rows);

    Some((top + layout.search_top, top + layout.search_bottom))
}

/// Test probe: `(search_slide, search_in_sight)` — slide share `0.0` (parked) ..= `1.0` (in sight
/// whole), and whether the field is meant to be in sight at all.
#[cfg(test)]
pub(super) fn the_search_slide() -> Option<(f32, bool)> {
    let playlist = THE_PLAYLIST.lock().ok()?;
    Some((playlist.search_slide, playlist.search_in_sight))
}

/// Test tick: `PinPlaylist::advance_the_search_by` over `millis` — advances the slide and, with the
/// field focused, the caret blink; answers whether either changed. Same call the tick's
/// `advance_the_search` makes with its measured cadence.
#[cfg(test)]
pub(super) fn slide_the_search_on(millis: u64) -> bool {
    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return false;
    };

    playlist.advance_the_search_by(std::time::Duration::from_millis(millis))
}

/// Test tick: force the caret blink phase over without waiting, by advancing to
/// `Instant::now() + interval * n` on the n-th call; answers whether the lit phase changed
/// (`CaretBlink::advance`).
///
/// GOTCHA: `n` grows by 1 per call because `advance` re-arms `due = now + interval`; reusing the same
/// offset would miss the second `due`.
#[cfg(test)]
pub(super) fn turn_the_caret_over() -> bool {
    use std::sync::atomic::AtomicU32;

    static HALVES: AtomicU32 = AtomicU32::new(1);

    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return false;
    };

    let interval = text_find::caret_blink();
    let halves = HALVES.fetch_add(1, std::sync::atomic::Ordering::AcqRel);
    let ahead = Instant::now() + interval * halves;

    playlist.blink.advance(ahead, interval)
}

/// Test probe: whether the caret blink is in its lit phase (`CaretBlink::lit`).
#[cfg(test)]
pub(super) fn the_caret_is_lit() -> bool {
    THE_PLAYLIST
        .lock()
        .map(|playlist| playlist.blink.lit())
        .unwrap_or(false)
}

/// Test hook: move the pointer off every row (`set_the_hover(..., None, false)`) — the state a tick
/// reaches when the cursor is outside the window; answers whether the band changed, `false` with no
/// band.
#[cfg(test)]
pub(super) fn the_pointer_has_left_the_band() -> bool {
    let Some((_, height, width, scale)) = the_band_of_the_pin() else {
        return false;
    };

    set_the_hover((height, width, scale), None, false)
}

/// Test hook: feed `notches` to `step_the_notches`; answers whether the band was up to take them
/// (`false` with no band), not whether the scroll position moved.
#[cfg(test)]
pub(super) fn step_the_notches_for_a_test(notches: i32) -> bool {
    if the_band_of_the_pin().is_none() {
        return false;
    }

    let _ = step_the_notches(notches);
    true
}

/// Test probe: `(shown.len(), scroll)` — drawn positions and first position in sight.
#[cfg(test)]
pub(super) fn the_rows_and_scroll() -> (usize, usize) {
    let playlist = match THE_PLAYLIST.lock() {
        Ok(playlist) => playlist,
        Err(_) => return (0, 0),
    };

    (playlist.shown.len(), playlist.scroll)
}

/// Feed one typed character into the band's search field: the road `WM_CHAR` takes in
/// `src/ui/preview_window/window_proc.rs` while `search_has_focus`. `edit_the_query` re-filters
/// (`refresh_the_shown(false)`), re-targets the slide, restarts the blink and marks the band dirty
/// (`the_box_has_moved`); no-op if the query text is unchanged.
pub(super) fn type_into_the_search(character: char) {
    if let Ok(mut playlist) = THE_PLAYLIST.lock() {
        playlist.edit_the_query(|query| query.insert(character));
    }
}

/// Answer one key for the band's search field while it holds the caret; returns whether the field
/// took the key (false => the pin's own key table handles it, so `↑`/`↓` still step the list).
///
/// CONTRACT: `Esc` clears the query then leaves the field; `Enter` only leaves it (query stays
/// applied). Otherwise `text_find::key_edit_with` must yield Backspace/Delete (word variants with
/// Ctrl), `Move(..)` (←/→, Home/End, word variants), SelectAll (`Ctrl+A`) or Paste (`Ctrl+V`);
/// everything else (`↑`/`↓` history, F3, `Ctrl+C/X/Z/Y`, ...) returns false for the pin.
pub(super) fn key_while_the_search_has_focus(vk: i32) -> bool {
    if !search_has_focus() {
        return false;
    }

    let held = text_find::Modifiers::polled();
    // `Esc` clears the query then leaves the field; `Enter` leaves it with the query still applied —
    // the two ways out of a field filtering a list under it.
    if vk == VK_ESCAPE.0 as i32 {
        if let Ok(mut playlist) = THE_PLAYLIST.lock() {
            playlist.clear_the_query();
            playlist.let_the_field_go();
        }
        return true;
    }
    if vk == VK_RETURN.0 as i32 {
        if let Ok(mut playlist) = THE_PLAYLIST.lock() {
            playlist.let_the_field_go();
        }
        return true;
    }

    // WHY shared key table: the band's field is the same editor widget as the find bar
    // (`text_find::key_edit_with`), so Backspace/Delete/caret moves behave identically on both; edits
    // a list's field has no use for (history, steps, switches) fall through to the pin by returning
    // false.
    let Some(edit) = text_find::key_edit_with(vk, held) else {
        return false;
    };
    let takes = matches!(
        edit,
        FindEdit::Backspace
            | FindEdit::DeleteForward
            | FindEdit::DeleteWordLeft
            | FindEdit::DeleteWordRight
            | FindEdit::Move(..)
            | FindEdit::SelectAll
            | FindEdit::Paste
    );
    if !takes {
        return false;
    }

    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return true;
    };
    match edit {
        FindEdit::Backspace => playlist.edit_the_query(|query| query.backspace()),
        FindEdit::DeleteForward => playlist.edit_the_query(|query| query.delete()),
        FindEdit::DeleteWordLeft => playlist.edit_the_query(|query| query.delete_word_left()),
        FindEdit::DeleteWordRight => playlist.edit_the_query(|query| query.delete_word_right()),
        FindEdit::SelectAll => playlist.query.select_all(),
        // `Ctrl+V`: clipboard read via `text_selection::clipboard_text`, then `Field::paste` runs
        // `text_find_field::sanitize_pasted` (one line, collapsed whitespace, `QUERY_LIMIT`); `WM_CHAR`
        // cannot carry a run, and paste is the only multi-character input a query gets.
        FindEdit::Paste => {
            if let Some(pasted) = unsafe { text_selection::clipboard_text(HWND::default()) } {
                playlist.edit_the_query(|query| query.paste(&pasted));
            }
        }
        FindEdit::Move(motion, extend) => {
            // Caret move only: no query change, so no re-filter and no `the_box_has_moved` — the key's
            // own caller repaints (this returns true), and restarting the blink keeps the caret solid
            // from the move (`CaretBlink`).
            playlist.query.move_caret(motion, extend);
            playlist
                .blink
                .restart(Instant::now(), text_find::caret_blink());
        }
        _ => {}
    }

    true
}

/// Focus the band's search field (`Ctrl`+`F` over a pin, `src/ui/preview_window/window_proc.rs`):
/// caret to the end of the existing query, answers false with no band. The field is put in sight
/// whole (`retarget_the_search` snaps the slide to 1.0) and the caret drawn solid from now.
pub(super) fn focus_the_search() -> bool {
    // A band that is down has no field on screen to put a caret in.
    if the_band_of_the_pin().is_none() {
        return false;
    }

    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return false;
    };
    playlist.search_focused = true;
    // ORDER: `search_focused` is set before `retarget_the_search`, so `held` snaps `search_slide` to
    // 1.0 (in sight whole, no slide-in); the blink restarts solid (`CaretBlink::restart`).
    playlist.retarget_the_search();
    playlist
        .blink
        .restart(Instant::now(), text_find::caret_blink());
    let end = playlist.query.text().len();
    playlist.query.place_caret(end, false);

    true
}

/// Test probe: `scrolled()` — `(row, offset_px)` for marquee rows the query currently shows.
#[cfg(test)]
pub(super) fn the_marquees_in_hand() -> Vec<(usize, i32)> {
    let Ok(playlist) = THE_PLAYLIST.lock() else {
        return Vec::new();
    };
    playlist.scrolled()
}

/// Advance every band marquee by one tick; answers whether any offset moved.
///
/// CONTRACT: engaged names hold `NAME_HOLD` at both ends and ping-pong `0..=travel`; released names
/// walk straight home with holds ignored (`audio_preview::NameScroll::advance`, `set_engaged`). A
/// marquee is dropped from `marquees` once `NameScroll::moves()` is false.
fn advance_the_marquees() -> bool {
    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return false;
    };
    if playlist.marquees.is_empty() {
        return false;
    }

    let now = Instant::now();
    let mut moved = false;

    playlist.marquees.retain_mut(|marquee| {
        let cadence = now.saturating_duration_since(marquee.last);
        let before = marquee.scroll.offset();
        marquee.scroll.advance(now, cadence);
        marquee.last = now;
        moved |= marquee.scroll.offset() != before;

        // Drop a marquee at rest: `moves()` is false only when `travel == 0` or released with offset 0;
        // keeping it would make the tick repaint for nothing (`audio_preview::NameScroll::moves`).
        marquee.scroll.moves()
    });

    moved
}

/// One tick of the search field: advance the slide toward `search_in_sight` and, while focused, the
/// caret blink; answers whether either changed (`PinPlaylist::advance_the_search_by`).
///
/// Target (`PinPlaylist::retarget_the_search`): pointer in reach, caret focus, or non-empty trimmed
/// query; `search_in_sight == false` parks the pill under the window's bottom edge. Ends snap exactly
/// (`slide_the_search_by`), so a parked field stops asking for repaints. Cadence is time since
/// `search_last`, updated here.
fn advance_the_search() -> bool {
    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return false;
    };

    let now = Instant::now();
    let cadence = now.saturating_duration_since(playlist.search_last);
    playlist.search_last = now;

    playlist.advance_the_search_by(cadence)
}

/// Pointer move over the band; answers whether hover or search state changed (repaint owed).
///
/// UNIT: `x`/`y` are window client px; the band starts at `top` window rows down, so a point above the
/// band (the card's bar) maps to no row. Returns false with no band.
pub(super) unsafe fn hover(x: i32, y: i32) -> bool {
    let Some(band) = the_band_of_the_pin() else {
        return false;
    };

    hover_at_the_band(band, Some((x, y)))
}

/// The band's answer to a pointer at window client `(x, y)` or at no point; answers whether any hover
/// or search state changed.
///
/// GOTCHA: this is the one place hover subtracts the band's `top` from the window row, so a window
/// `hover` move and the tick's `pin_playlist_hover_refresh` (client coords) name the same row. WHY the
/// geometry is passed in: the tick calls this under `PIN_STATE`, where `the_band_of_the_pin()` would
/// re-lock it (see `set_the_hover`).
fn hover_at_the_band(
    (top, height, width, scale): (i32, i32, i32, f32),
    at: Option<(i32, i32)>,
) -> bool {
    // `near` = pointer in reach of the search pill: x within `playlist_reach` of the window's width
    // and local y from `search_field_top(height, scale) - reach` down to `height + reach`; the pill
    // floats over the band's bottom rows (`pin_chrome::search_field_top`,
    // `pin_chrome::playlist_reach`). Only `near` asks for the field; rows still come only from inside
    // the band's own box (below).
    let reach = pin_chrome::playlist_reach(scale);
    let field_top = pin_chrome::search_field_top(height, scale);
    let (local, near) = match at {
        Some((x, y)) => {
            let local = y - top;
            let near = x >= -reach
                && x < width + reach
                && local >= field_top - reach
                && local < height + reach;

            // UNIT: row hit-test is the band rect only (x in 0..width, local in 0..height); the reach
            // never picks a row.
            (
                Some(local)
                    .filter(|local| (0..height).contains(local))
                    .filter(|_| (0..width).contains(&x)),
                near,
            )
        }
        None => (None, false),
    };

    set_the_hover((height, width, scale), local, near)
}

/// Tick poll of the band's hover row; answers whether hover or search state changed.
///
/// WHY: a departed pointer sends no more mouse moves, so the tick asks the cursor itself (the
/// `event_loop` tick passes `pin_input::cursor_screen_point()` into `refresh_pin_chrome`; same reason
/// as `pin_audio_hover_refresh`).
/// GOTCHA: rows come from `pin_input::the_point_in_the_window` (live `GetClientRect` +
/// `ScreenToClient`, DPI-exact), not arithmetic on the pin's projected content box; a point outside
/// the window maps outside the band rect and clears `hovered`. `picked` is never touched.
/// Returns false (no change) with no band, no cursor point, or a point that cannot be mapped.
pub(super) fn pin_playlist_hover_refresh(
    pin: &PinnedPreview,
    hwnd: HWND,
    cursor: Option<(i32, i32)>,
) -> bool {
    let Some((top, height)) = pin_playlist_band(pin) else {
        return false;
    };
    let Some((x, y, width)) = cursor.and_then(|at| the_point_in_the_window(hwnd, at)) else {
        return false;
    };

    hover_at_the_band((top, height, width, pin.dpi as f32 / 96.0), Some((x, y)))
}

/// Name the band row under a right-click, for the window's own menu: the row the card's three hand-off
/// rows (`Open in Default App`, `Open With...`, `Open Path`) act on while the menu is up, and the row
/// washed half a pick's lift (see `pin_chrome::PlaylistBand::named`, `pin_menu::open_pin_menu`).
///
/// UNIT: `cursor` is screen px — the press point, not the live pointer (the menu panel is already
/// under the pointer; `pin_input::the_point_in_the_window` converts it to client coords).
/// CONTRACT: no band, no point, or no row (band pad, field pill, hidden row) clears the name, so
/// `the_file_a_menu_named` is `None` and `pin_menu::open_pinned_row` falls back to the pinned file.
/// Answers whether `named` changed (repaint owed); `pin_menu::open_pin_menu` repaints unconditionally.
pub(super) fn name_the_row_a_menu_is_over(hwnd: HWND, cursor: Option<(i32, i32)>) -> bool {
    let band = pin_state().and_then(|pinned| {
        let pin = pinned.pin()?;
        let (top, height) = pin_playlist_band(pin)?;

        Some((top, height, pin.dpi as f32 / 96.0))
    });
    let Some((top, height, scale)) = band else {
        // No band: forget any named row — the wash belongs to the menu and goes with it.
        return forget_the_row_a_menu_named();
    };
    let Some((x, y, width)) = cursor.and_then(|at| the_point_in_the_window(hwnd, at)) else {
        return forget_the_row_a_menu_named();
    };

    let Some(named) = named_row_at_the_band((top, height, width, scale), x, y) else {
        return forget_the_row_a_menu_named();
    };

    mark_the_row_a_menu_named(Some(named))
}

/// Row under a right-click at window client `(x, y)`, or `None`: outside the band rect, on the search
/// pill while `search_slide > 0.0`, on a row pad, or on a row the query hides. Row mapping matches
/// `set_the_hover` (`pin_chrome::playlist_row_at` → `row_at_position`).
fn named_row_at_the_band(
    (top, height, width, scale): (i32, i32, i32, f32),
    x: i32,
    y: i32,
) -> Option<usize> {
    let local = y - top;
    if local < 0 || local >= height || !(0..width).contains(&x) {
        return None;
    }

    let playlist = THE_PLAYLIST.lock().ok()?;
    // GOTCHA: the pill floats over the last rows (no reserved strip), so a right-click on it names no
    // row — same rule as `press`; see `src/text/pin_chrome/playlist.rs::paint_search`.
    let layout = pin_chrome::playlist_layout(width, height, scale, playlist.shown.len());
    if playlist.search_slide > 0.0 && pin_chrome::search_field_holds(&layout, x, local) {
        return None;
    }

    pin_chrome::playlist_row_at(&layout, playlist.scroll, playlist.shown.len(), local)
        .and_then(|position| playlist.row_at_position(position))
}

/// Drop the row a right-click named when the menu goes; answers whether `named` changed (repaint
/// owed). Called from `pin_menu`'s close/dismiss/hand-off exit paths and on a naming miss
/// (`name_the_row_a_menu_is_over`).
pub(super) fn forget_the_row_a_menu_named() -> bool {
    mark_the_row_a_menu_named(None)
}

/// Write `named` in one place; answers whether it changed (repaint owed).
fn mark_the_row_a_menu_named(named: Option<usize>) -> bool {
    // ORDER: `the_band_of_the_pin` (takes, then releases, `PIN_STATE`) before `THE_PLAYLIST.lock()`; the
    // tick holds `PIN_STATE` while locking `THE_PLAYLIST` (`refresh_pin_chrome` → `set_the_hover`), so
    // taking `THE_PLAYLIST` first and `PIN_STATE` under it would deadlock (see `the_band_of_the_pin`).
    let band = the_band_of_the_pin().map(|(_, height, width, scale)| (height, width, scale));

    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return false;
    };
    if playlist.named == named {
        return false;
    }

    playlist.named = named;
    // `named` is one of the four marquee rows (`set_the_marquee`), so re-run it: the newly named row's
    // long name starts travelling, the old one winds back home.
    if let Some((height, width, scale)) = band {
        let layout = pin_chrome::playlist_layout(width, height, scale, playlist.shown.len());
        playlist.set_the_marquee(&layout, scale);
    }

    true
}

/// File the card's three hand-off rows act on while the menu is up: `order[named]` if the band is open
/// and `named` is still in `shown`; `None` otherwise (band down, no named row, or row filtered out).
///
/// CONTRACT: `None` => caller `pin_menu::open_pinned_row` falls back to `pinned_path()`; locks
/// `THE_PLAYLIST` only.
pub(super) fn the_file_a_menu_named() -> Option<PathBuf> {
    if !the_band_is_open() {
        return None;
    }

    let playlist = THE_PLAYLIST.lock().ok()?;
    let row = playlist.named?;
    playlist
        .shown
        .contains(&row)
        .then(|| playlist.order.get(row).cloned())
        .flatten()
}

/// Test probe: `named` — the row a right-click named while the menu is up.
#[cfg(test)]
pub(super) fn the_row_a_menu_named() -> Option<usize> {
    THE_PLAYLIST.lock().ok()?.named
}

/// Write the band's hover from band-local row `local` (`None` = no row) plus `near` (pointer in reach
/// of the search pill); answers whether hovered or search state changed (repaint owed).
///
/// ORDER: `hovered` is written and `set_the_marquee` runs before `pointer_in_reach`/
/// `retarget_the_search`; the return also compares `(search_in_sight, search_slide, search_focused)`
/// before/after. WHY geometry is a parameter: the tick path reaches this while `PIN_STATE` is held
/// (`pin_playlist_hover_refresh`), so it must not call `the_band_of_the_pin()`.
fn set_the_hover(band: (i32, i32, f32), local: Option<i32>, near: bool) -> bool {
    let (height, width, scale) = band;
    let Ok(mut playlist) = THE_PLAYLIST.lock() else {
        return false;
    };

    let layout = pin_chrome::playlist_layout(width, height, scale, playlist.shown.len());
    // UNIT: `local` is a position in `shown`; `hovered` is the row index `shown[position]`
    // (`row_at_position`) — marquees/stripes are rows, scroll/pointer are positions.
    let hovered = local.and_then(|y| {
        pin_chrome::playlist_row_at(&layout, playlist.scroll, playlist.shown.len(), y)
            .and_then(|position| playlist.row_at_position(position))
    });

    let changed = playlist.hovered != hovered;
    playlist.hovered = hovered;
    playlist.set_the_marquee(&layout, scale);

    // `near` (field rows + reach, from `hover_at_the_band`) drives `pointer_in_reach` and hence
    // `retarget_the_search`; `hovered` comes only from a row inside the band rect, so a pad or the
    // reach never hovers a row.
    //
    // INVARIANT: this never changes `search_focused` — a pointer leaving does not drop the caret
    // (`blur_the_search` is press-only). A focused field or non-empty trimmed query is pinned in sight
    // whole because `retarget_the_search` snaps `search_slide = 1.0` when held.
    let was = (
        playlist.search_in_sight,
        playlist.search_slide,
        playlist.search_focused,
    );
    playlist.pointer_in_reach = near;
    playlist.retarget_the_search();

    changed
        || (
            playlist.search_in_sight,
            playlist.search_slide,
            playlist.search_focused,
        ) != was
}

/// Press on the band; answers whether the band took the press — true for an edge strip, the field
/// pill, the scrollbar track, a row, or the band's pad; false with no band, above the band, or on
/// the card's own window buttons.
///
/// - Edge strip (`pin_chrome::playlist_edge_at`, unless `the_edge_is_the_cards`): `SetCapture`,
///   `pressed`, `resizing` with the screen row, current `HEIGHT` and card `content`; picks no row.
/// - Field pill (`search_slide > 0.0` && `search_field_holds`): focuses the field, sets
///   `pointer_in_reach`, restarts the blink, re-targets; clear × empties the query; double-click
///   selects the word (`text_find_field::Field::select_word`; a repeat on that word selects the whole
///   query); otherwise places the caret and starts a selection drag (`SetCapture`, `pressed`,
///   `selecting`).
/// - Otherwise `let_the_field_go` (query kept), then scrollbar track (`pin_chrome::playlist_thumb_grab`,
///   `SetCapture`, `pressed`, `thumb`), else the row under the point: pick it, `pressed`, refresh
///   marquees; a double-click also returns the row's file for `show_pinned_file`.
///
/// CONTRACT: a double-click on a row shows that file like a listing pick, bypassing
/// `pin_update_enabled` (`show_pinned_file`); a press on the band never drags the window (card presses
/// do). ORDER: `pin_input::pinned_press_on` asks the band after the frame-edge, volume/fps popup and
/// menu arms, and before the caption band, transport bar, card controls and card pan; answered later,
/// a band press would become a card press picking nothing.
pub(super) unsafe fn press(hwnd: HWND, x: i32, y: i32, double_click: bool) -> bool {
    let Some((top, height, width, scale)) = the_band_of_the_pin() else {
        return false;
    };

    // Edge strips are the window's first/last `EDGE_PIXELS` rows (`pin_chrome::PlaylistEdge`); a press
    // there starts a height drag, never a row pick — the card is fixed, only the band resizes.
    if let Some(edge) = pin_chrome::playlist_edge_at(top, height, scale, y) {
        // GOTCHA: the card's four window buttons live in the window's first rows, so the top edge is
        // skipped there (`the_edge_is_the_cards`) and cannot swallow the close button.
        if !the_edge_is_the_cards(edge, x, y) {
            let _ = SetCapture(hwnd);
            let content = pin_state()
                .and_then(|pinned| pinned.pin().map(|pin| pin.content))
                .unwrap_or_default();
            if let Ok(mut playlist) = THE_PLAYLIST.lock() {
                playlist.pressed = true;
                playlist.resizing = Some(PlaylistResize {
                    edge,
                    from: screen_y(hwnd, x, y),
                    height: HEIGHT.load(Ordering::Acquire),
                    content,
                });
            }
            return true;
        }
    }

    let local = y - top;
    if local < 0 || local >= height {
        return false;
    }

    let opened = {
        let Ok(mut playlist) = THE_PLAYLIST.lock() else {
            return true;
        };
        let layout = pin_chrome::playlist_layout(width, height, scale, playlist.shown.len());

        // GOTCHA: the pill floats over the last rows (no reserved strip), so it takes presses only
        // while `search_slide > 0.0` and the point is inside it; rows under it stay pressable while it
        // is parked (`src/text/pin_chrome/playlist.rs::paint_search`).
        let reached_for_the_field =
            playlist.search_slide > 0.0 && pin_chrome::search_field_holds(&layout, x, local);
        if reached_for_the_field {
            // ORDER: `search_focused`/`pointer_in_reach` before `retarget_the_search` (held => slide
            // snaps to 1.0); blink restarts solid from the press (`CaretBlink::restart`).
            playlist.search_focused = true;
            playlist.pointer_in_reach = true;
            playlist
                .blink
                .restart(Instant::now(), text_find::caret_blink());
            playlist.retarget_the_search();

            if pin_chrome::search_close_holds(&layout, x, local) {
                // Clear ×: empties the query but keeps `search_focused`; the field stays focused and in
                // sight (`retarget_the_search`) and the list returns (`refresh_the_shown`).
                playlist.clear_the_query();
                playlist.retarget_the_search();
            } else {
                let at = pin_chrome::search_index_at(&layout, playlist.query.text(), x, scale);
                if double_click {
                    // Double-click: `Field::select_word` takes the word at `at`, or `select_all` if
                    // that word is already the selection; no capture/`selecting` armed.
                    playlist.query.select_word(at);
                    playlist
                        .blink
                        .restart(Instant::now(), text_find::caret_blink());
                } else {
                    // Single press: place caret (anchor = caret), capture the pointer, arm
                    // `pressed`/`selecting`; `drag` extends the selection from this anchor.
                    playlist.query.place_caret(at, false);
                    let _ = SetCapture(hwnd);
                    playlist.pressed = true;
                    playlist.selecting = true;
                }
            }
            None
        } else {
            // Press elsewhere on the band leaves the field but keeps the query
            // (`let_the_field_go`); the pill parks only if `retarget_the_search` says nothing holds
            // it (non-empty query keeps it in sight). `pointer_in_reach` is not forced here — the
            // tick's `hover_at_the_band` recomputes it from the cursor.
            playlist.let_the_field_go();

            // ORDER: scrollbar track before rows — a press on the bar scrolls, never picks the row
            // under it; a press off the thumb grabs its midpoint so the thumb jumps to the pointer
            // (`pin_chrome::playlist_thumb_grab`, `pin_chrome::playlist_scroll_at`).
            if pin_chrome::playlist_track_holds(&layout, x, local) {
                let grab = pin_chrome::playlist_thumb_grab(
                    &layout,
                    playlist.scroll,
                    playlist.shown.len(),
                    local,
                );
                // SetCapture so a thumb drag is followed outside the window (same as the edge drag).
                let _ = SetCapture(hwnd);
                playlist.pressed = true;
                playlist.thumb = Some(grab);
                playlist.scroll =
                    pin_chrome::playlist_scroll_at(&layout, playlist.shown.len(), local - grab);
                None
            } else {
                let Some(position) = pin_chrome::playlist_row_at(
                    &layout,
                    playlist.scroll,
                    playlist.shown.len(),
                    local,
                ) else {
                    // Band pad (between rows / below the last row): consume the press, pick nothing —
                    // the card must not answer it.
                    return true;
                };
                let Some(index) = playlist.row_at_position(position) else {
                    return true;
                };

                playlist.pressed = true;
                playlist.picked = Some(index);
                playlist.set_the_marquee(&layout, scale);

                double_click
                    .then(|| playlist.order.get(index).cloned())
                    .flatten()
            }
        }
    };

    if let Some(path) = opened.as_deref() {
        show_pinned_file(path);
    }
    render_layered_preview(hwnd);

    true
}

/// Pointer move while a band gesture is in flight; answers whether the move was the band's.
///
/// Three gestures, in order:
/// - `selecting`: field selection drag — caret follows client `x` (`pin_chrome::search_index_at`,
///   extend=true), blink restarts when it moved, repaint on change.
/// - `thumb`: scrollbar drag — `y - top - grab` mapped by `pin_chrome::playlist_scroll_at`, repaint
///   on change.
/// - `resizing`: band height — `travel = screen_y(hwnd) - resize.from`, Bottom `resize.height +
///   travel`, Top `resize.height - travel`, clamped `floor..=CEILING.max(floor)`, snapped to whole
///   rows; Top also shifts `pin.content` top/bottom by `resize.height - height` and moves the window
///   (`SetWindowPos`) before repaint.
///
/// UNIT: height travel is screen px from the press origin because a top-edge drag moves the window
/// itself, so a window-coordinate drag would chase itself; selection/thumb drags use window coords.
/// Returns false with no band or no gesture in flight.
pub(super) unsafe fn drag(hwnd: HWND, x: i32, y: i32) -> bool {
    let (resize, thumb, selecting) = match THE_PLAYLIST.lock() {
        Ok(playlist) => (playlist.resizing, playlist.thumb, playlist.selecting),
        Err(_) => return false,
    };

    let Some((top, height, width, scale)) = the_band_of_the_pin() else {
        return false;
    };

    if selecting {
        // Selection drag: anchor stays at the press point, caret follows the pointer (`extend =
        // true`), so the wash spans the two ends; keys then act on `Field::selection`. x is not
        // clamped to the pill — the drag keeps extending outside the box while capture holds.
        let Ok(mut playlist) = THE_PLAYLIST.lock() else {
            return true;
        };
        let layout = pin_chrome::playlist_layout(width, height, scale, playlist.shown.len());
        let at = pin_chrome::search_index_at(&layout, playlist.query.text(), x, scale);
        let moved = playlist.query.place_caret_changed(at, true);
        if moved {
            // Restart blink so the bar draws solid from the move (`CaretBlink::restart`).
            playlist
                .blink
                .restart(Instant::now(), text_find::caret_blink());
        }
        drop(playlist);

        if moved {
            render_layered_preview(hwnd);
        }
        return true;
    }

    if let Some(grab) = thumb {
        let Ok(mut playlist) = THE_PLAYLIST.lock() else {
            return true;
        };
        let layout = pin_chrome::playlist_layout(width, height, scale, playlist.shown.len());
        let scrolled =
            pin_chrome::playlist_scroll_at(&layout, playlist.shown.len(), y - top - grab);

        if scrolled != playlist.scroll {
            playlist.scroll = scrolled;
            drop(playlist);
            render_layered_preview(hwnd);
        }
        return true;
    }

    let Some(resize) = resize else {
        return false;
    };

    let floor = pin_chrome::snapped_playlist_height(
        pin_chrome::playlist_row_height(scale) * TWO_ROWS,
        scale,
    );
    let ceiling = CEILING.load(Ordering::Acquire).max(floor);
    let travel = screen_y(hwnd, x, y) - resize.from;

    let height = match resize.edge {
        pin_chrome::PlaylistEdge::Bottom => resize.height + travel,
        pin_chrome::PlaylistEdge::Top => resize.height - travel,
    }
    .clamp(floor, ceiling);
    // Snap the dragged height to whole rows (+ pad) so the list never ends in a half row; floor and
    // ceiling are already snapped, re-clamp after snapping (`pin_chrome::snapped_playlist_height`).
    let height = pin_chrome::snapped_playlist_height(height, scale).clamp(floor, ceiling);

    if height == HEIGHT.load(Ordering::Acquire) {
        return true;
    }
    HEIGHT.store(height, Ordering::Release);

    // Top edge: same height math as Bottom, then shift `pin.content` top and bottom by
    // `carried = resize.height - height` so the card keeps its height and moves with the window top;
    // the window's own bottom stays fixed (see `pin_chrome::PlaylistEdge`).
    if matches!(resize.edge, pin_chrome::PlaylistEdge::Top) {
        let carried = resize.height - height;
        with_pin(|pin| {
            pin.content = (
                resize.content.0,
                resize.content.1 + carried,
                resize.content.2,
                resize.content.3 + carried,
            );
        });

        // ORDER: `SetWindowPos` before paint — `render_layered_preview` reads `GetWindowRect(hwnd)`, so
        // a moved top-left must be in place first; a bottom-edge drag keeps the place and only changes
        // the size, which the paint's own `UpdateLayeredWindow` commits (see
        // `render_pinned_preview_at`).
        if let Some((window, width, height)) = pinned_window_box() {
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
    render_layered_preview(hwnd);

    true
}

/// Screen y of window client point `(x, y)` (`client_to_screen`): the fixed drag origin for the band
/// edges. UNIT: screen px (see `drag`).
fn screen_y(hwnd: HWND, x: i32, y: i32) -> i32 {
    client_to_screen(hwnd, x, y).1
}

/// Band resize edge at window client `(x, y)` for the pin-drag cursor check
/// (`src/ui/preview_window/pin_drag.rs`: `IDC_SIZENS` over the band), or `None` with no band, no edge,
/// or on the card's own window buttons (`the_edge_is_the_cards`).
pub(super) fn edge_at(x: i32, y: i32) -> Option<pin_chrome::PlaylistEdge> {
    let (top, height, _, scale) = the_band_of_the_pin()?;
    let edge = pin_chrome::playlist_edge_at(top, height, scale, y)?;

    (!the_edge_is_the_cards(edge, x, y)).then_some(edge)
}

/// Whether the band edge at `(x, y)` is claimed by the card instead: only `Top` (the window's first
/// rows) can collide, where `src/ui/preview_window/pin_lifecycle.rs::pin_audio_window_buttons_at`
/// answers the card's four window buttons (AlwaysOnTop, Detach, Minimize, Close). Buttons win so the
/// top edge strip cannot swallow the close button.
fn the_edge_is_the_cards(edge: pin_chrome::PlaylistEdge, x: i32, y: i32) -> bool {
    if !matches!(edge, pin_chrome::PlaylistEdge::Top) {
        return false;
    }

    pin_state()
        .and_then(|pinned| {
            pinned
                .pin()
                .map(|pin| pin_audio_window_buttons_at(pin, x, y))
        })
        .unwrap_or(false)
}

/// Release of a press the band took; answers whether it was the band's. Always clears `pressed`,
/// `thumb`, `selecting` and `resizing`; with `pressed` false returns false without releasing capture
/// or repainting.
///
/// CONTRACT: `ReleaseCapture` + repaint only when a height drag, thumb drag or selection was in
/// flight; a row press just clears `pressed` (the press already repainted). GOTCHA: releasing a capture
/// the band never took re-enters `WM_CAPTURECHANGED` → `pin_drag::pin_capture_lost` and would clear
/// another arm's armed state before it read it — hence the `pressed` gate every pinned-window release
/// arm keeps.
pub(super) unsafe fn release(hwnd: HWND) -> bool {
    let (pressed, dragging, thumb, selecting) = match THE_PLAYLIST.lock() {
        Ok(mut playlist) => {
            // INVARIANT: `pressed` is consumed (`mem::take`), never left set; left set, it would
            // swallow later releases (card drags, caption buttons) and leave a capture held.
            let pressed = std::mem::take(&mut playlist.pressed);
            let thumb = playlist.thumb.take();
            let selecting = std::mem::take(&mut playlist.selecting);
            (pressed, playlist.resizing.take(), thumb, selecting)
        }
        Err(_) => return false,
    };
    if !pressed {
        return false;
    }

    // Every band gesture that took capture (`resizing`, `thumb`, `selecting`) gives it back here; a
    // row press took none.
    if dragging.is_some() || thumb.is_some() || selecting {
        let _ = ReleaseCapture();
        render_layered_preview(hwnd);
    }

    true
}

/// `WM_CAPTURECHANGED` settle for the band (called by `pin_drag::pin_capture_lost`): clears `pressed`,
/// `selecting`, `resizing` and `thumb` — no gesture is left armed on a pointer the window no longer
/// captures.
pub(super) fn the_capture_was_lost() {
    if let Ok(mut playlist) = THE_PLAYLIST.lock() {
        playlist.pressed = false;
        playlist.selecting = false;
        playlist.resizing = None;
        playlist.thumb = None;
    }
}

/// Screen box `(left, top, right, bottom)` of the open playlist band, published to
/// `crate::app::seam::PIN_PLAYLIST_BAND` each preview tick for `src/shell/wheel_input.rs::wheel_hook_proc`
/// (a notch over it steps rows instead of zooming). GOTCHA: uses `pin_window::pin_state_try` (the
/// hook road may not block on `PIN_STATE`), same rule as `pin_model::pin_zoom_keep_alive_try`; `None`
/// when the band is down or no pin stands.
pub(crate) fn pin_playlist_keep_alive_try() -> Option<(i32, i32, i32, i32)> {
    if !the_band_is_open() {
        return None;
    }

    let pinned = pin_window::pin_state_try()?;
    let pin = pinned.pin()?;
    let (top, height) = pin_playlist_band(pin)?;
    let (left, window_top, right, _) = pin.window_box();

    Some((left, window_top + top, right, window_top + top + height))
}

/// Paint the playlist band into the bottom `paint.playlist` window rows of `out`: renders into the
/// reused band-sized `surface` (`PLAYLIST_SURFACE`, `src/ui/preview_window/paint.rs`) through
/// `pin_chrome::paint_playlist`, then row-copies `width * 4` bytes per row to
/// `out[(band_top + row) * stride..]`.
///
/// INVARIANT: the band must be opaque (theme page, alpha 255): a layered window is hit-tested by its
/// pixel alpha, so a transparent band pixel lets a press fall through to the listing behind the pin.
/// Returns early when `paint.playlist <= 0`, `width <= 0`, `paint.playlist > height`, no
/// `ChromePalette::current()`, or a poisoned `THE_PLAYLIST` lock.
pub(super) unsafe fn paint_the_band(
    out: &mut [u8],
    surface: &DibSurface,
    stride: usize,
    width: i32,
    height: i32,
    paint: &PinnedPaint,
) {
    if paint.playlist <= 0 || width <= 0 || paint.playlist > height {
        return;
    }

    let Some(palette) = pin_chrome::ChromePalette::current() else {
        return;
    };

    let band_top = height - paint.playlist;
    let scale = paint.dpi as f32 / 96.0;

    // WHY lock held for the paint: painting straight from the rows avoids cloning them every marquee
    // frame; reads `rows`, `shown`, `showing`, `picked`, `named`, `scroll` and `scrolled()` directly.
    let Ok(playlist) = THE_PLAYLIST.lock() else {
        return;
    };
    // UNIT: `layout`/`scroll`/`first`/`total` count positions in `shown`, while `rows`/`showing`/
    // `picked`/`named`/`scrolled` are row indices into `rows` (`row_at_position` maps).
    let layout = pin_chrome::playlist_layout(width, paint.playlist, scale, playlist.shown.len());
    let first = playlist.scroll.min(playlist.shown.len());
    let search = playlist.the_search(playlist.search_focused);
    // `NO_MATCHES` only when rows exist but `shown` is empty; a genuinely empty walk draws no note.
    let note = (playlist.shown.is_empty() && !playlist.rows.is_empty()).then_some(NO_MATCHES);
    // `scrolled()` = `(row, offset_px)` for visible marquee rows, including released rows still winding
    // home; paint gets offsets, not the hover/pick rows (`set_the_marquee`).
    let scrolled = playlist.scrolled();
    let band = pin_chrome::PlaylistBand {
        layout,
        rows: &playlist.rows,
        shown: &playlist.shown,
        first,
        total: playlist.shown.len(),
        showing: playlist.showing,
        picked: playlist.picked,
        named: playlist.named,
        scrolled: &scrolled,
        search: Some(search),
        note,
    };

    pin_chrome::paint_playlist(surface, &palette, &band, scale);
    drop(playlist);

    // Band is opaque, so a straight row copy is the whole composite (no blending under it).
    // ORDER: commit the batch `paint_playlist` drew into `surface` before the non-GDI copy.
    let _ = unsafe { windows::Win32::Graphics::Gdi::GdiFlush() };
    let source = std::slice::from_raw_parts(
        surface.bits(),
        surface.width as usize * surface.height as usize * 4,
    );
    let rows = (height - band_top).min(surface.height as i32).max(0) as usize;
    let count = width as usize * 4;

    for row in 0..rows {
        let from = row * surface.width as usize * 4;
        let to = (band_top as usize + row) * stride;
        if from + count > source.len() || to + count > out.len() {
            break;
        }
        out[to..to + count].copy_from_slice(&source[from..from + count]);
    }
}

/// Full travel time of the search field slide, either direction. UNIT: ms (`200` = 1/5 s);
/// `PinPlaylist::slide_the_search_by` turns a tick cadence into a share of this.
const SEARCH_SLIDE_MS: u64 = 200;

/// Note drawn at the first row when `shown` is empty but `rows` is not (the query hid everything), in
/// the muted facts style (`paint_playlist`).
const NO_MATCHES: &str = "No names match";

/// Fraction of the work-area height a band opens at when `HEIGHT` holds no remembered value (> 0).
/// UNIT: fraction of `work_area_at(...)` height (`toggle`); snapped to rows before `HEIGHT` is set.
const DEFAULT_SHARE_OF_THE_DISPLAY: f32 = 0.6;
/// Upper bound on a band's height as a fraction of the work-area height: `toggle`'s ceiling (snapped,
/// floored at the `TWO_ROWS` minimum, stored in `CEILING`) and `drag`'s clamp.
const MOST_OF_THE_DISPLAY: f32 = 0.9;

/// Minimum band height in rows: floor is `snapped_playlist_height(row_height * TWO_ROWS, scale)` in
/// `toggle`/`drag`; one row would leave no second row to scroll to.
const TWO_ROWS: i32 = 2;

/// Reset `THE_PLAYLIST` to `PinPlaylist::default()` (rows, order, filter, scroll, hover/pick/named,
/// marquees, search slide); called by `pin_lifecycle::end_pin_beside_the_state` and
/// `src/ui/preview_window.rs::clear_idle_caches` (away flush via `src/app/away_flush.rs::flush_the_caches`).
/// Does not touch the session statics `OPEN`/`HEIGHT`/`CEILING`/`DIRTY`/`PROBED`/`STEPPED`.
pub(crate) fn clear_playlist() {
    if let Ok(mut playlist) = THE_PLAYLIST.lock() {
        *playlist = PinPlaylist::default();
    }
}
