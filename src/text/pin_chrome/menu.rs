//! Geometry and paint for the right-click menu of a pinned window (and its collapse bubble):
//! panel placement, flyout tier, rows/marks/bands, hit-testing and pixel paint.
//!
//! CONTRACT: rows are caller-supplied ([`MenuRow`]); this module never decides what a press means.
//! `menu_row_at` returns the 0-based index into `rows` (separator and disabled rows included);
//! callers map it to their own row table (`src/ui/preview_window/pin_menu.rs::card_menu_press`,
//! `src/ui/preview_window/pin_bubble.rs::bubble_menu_press`).
//!
//! Paint mirrors `src/text/pin_chrome/bubble.rs::paint_tooltip`: flat `palette.hover(0.0)` panel,
//! `palette.hover(0.15)` hairline, black 0.32 shadow, all drawn straight into the buffer; GDI
//! labels go onto a caller-blanked `DibSurface` and are composited back over `panel` through
//! `bubble::composite_text_into`. Whole-window surface: [`paint_menu_popup`]
//! (`src/ui/preview_window/pin_menu_window.rs::render_pin_menu`); panel-sized surface:
//! [`paint_menu_popup_at`] with `surface_origin` (`src/ui/preview_window/pin_bubble.rs::render_pin_bubble`).
//!
//! Width: every panel (main menu and flyout alike) is measured from its own rows at the display
//! scale by [`menu_main_panel_width`] (longest label + marker column + pad + right room, floored at
//! `MENU_PANEL_MIN_PIXELS`, clamped to `width.max(8)`). The only fixed width is the flyout *room*
//! [`MENU_PANEL_WIDTH_PIXELS`], read only by [`menu_flyout_tier`], so door arrows on a menu with no
//! flyout up already match the side the flyout opens on.

use super::bubble::composite_text_into;
use super::primitives::{
    caption_style, fill_box, fill_disc, fill_polygon, fill_round_rect, measure_text,
    stroke_round_rect, stroke_segment, surface_pixels, ChromePalette,
};
use crate::text::text_paint::{self, DibSurface};
use windows::Win32::Foundation::RECT;

/// Logical px room the flyout tier places a flyout in ([`menu_flyout_tier`]); scaled by the
/// display factor and clamped to `width.max(8)` in `menu_panel_sizes`.
///
/// Not a panel width: every panel is measured from its own rows ([`menu_main_panel_width`]) and a
/// flyout's width is that measurement clamped to its side room (`menu_flyout_from_menu`).
/// WHY fixed: `menu_popup_from_point` asks the tier for the door arrows without any flyout rows; a
/// tier decided by the flyout's measured width would flip arrows when the flyout opened. Sized to
/// hold the real flyout rows (longest English: `From the Middle`, `tray.audio_seek.middle`; test
/// `src/text/pin_chrome/tests/menu.rs::every_flyout_panel_is_measured_from_its_own_rows`) with room
/// to spare.
pub(super) const MENU_PANEL_WIDTH_PIXELS: f32 = 150.0;
/// Logical px nominal height of a menu row (scaled in `menu_panel_sizes`); a
/// `MenuMark::Separator` row takes half ([`menu_band_height`]).
const MENU_ROW_HEIGHT_PIXELS: f32 = 22.0;
/// Logical px pad inside every panel edge around its rows (scaled in `menu_panel_sizes`); also
/// the left inset before the marker column and the right clip inset in `paint_menu_popup_at`.
pub(super) const MENU_PAD_PIXELS: f32 = 6.0;

/// Logical px shadow drop below a panel: `paint_menu_popup_at` draws a black 0.32 rounded rect
/// offset down by the scaled value; `src/ui/preview_window/pin_menu_window.rs::render_pin_menu`
/// adds the scaled value to its window's bottom so the shadow is not clipped.
pub(crate) const MENU_SHADOW_PIXELS: f32 = 2.0;
/// Logical px reserved right of a panel's longest label = `MENU_PAD_PIXELS` +
/// `MENU_MARKER_ROOM_PIXELS`, mirroring the left inset (pad + marker column) so the longest label
/// sits as far from the right edge as from the left. Read by `menu_main_panel_width_with` for every
/// panel (main menu and flyout alike).
pub(super) const MENU_PANEL_RIGHT_ROOM_PIXELS: f32 = MENU_PAD_PIXELS + MENU_MARKER_ROOM_PIXELS;

/// Logical px floor for a measured panel width ([`menu_main_panel_width_with`], applied before the
/// `width.max(8)` window clamp) and the minimum side room `menu_flyout_tier` needs to narrow a
/// flyout beside the menu rather than falling through to the split branch.
/// GOTCHA: the window clamp still holds a panel narrower than this when the window itself is
/// narrower than the floor (test
/// `src/text/pin_chrome/tests/menu.rs::a_menu_that_would_run_off_the_window_stays_inside_it`).
/// The floor binds only for short synthetic rows (test
/// `src/text/pin_chrome/tests/menu.rs::a_menu_of_one_character_rows_does_not_collapse_below_the_floor`);
/// real labels such as `Open in Default App` and `Minimize to Taskbar` measure well past it.
pub(super) const MENU_PANEL_MIN_PIXELS: f32 = 64.0;

/// Logical px gap between the main menu panel and its flyout panel ([`menu_flyout_tier`],
/// [`menu_flyout_from_menu`]), also trimmed from a side room before measuring a flyout.
const MENU_PANEL_GAP_PIXELS: f32 = 4.0;
/// Logical px corner radius of the panel and its hairline; equals the tooltip's
/// `bubble::TOOLTIP_RADIUS`.
const MENU_RADIUS: f32 = 4.0;

/// Logical px marker column width before the labels: mark centre x is `panel.left + pad +
/// marker_room / 2` in `paint_menu_popup_at`, and its scaled value is part of every measured panel
/// ([`menu_main_panel_width_with`]).
pub(super) const MENU_MARKER_ROOM_PIXELS: f32 = 16.0;
/// Logical px radius of a `MenuMark::Bullet` disc (`fill_disc`, scaled floor 0.5 px).
const MENU_MARKER_RADIUS_PIXELS: f32 = 2.5;
/// Logical px nominal side of a `MenuMark::Check(true)` mark: `paint_menu_check` uses
/// `round(MENU_CHECK_PIXELS * scale).max(5.0)` and `third = side / 3.0`. `Check(false)` draws
/// nothing, no box.
const MENU_CHECK_PIXELS: f32 = 9.0;
/// Logical px bounding size of a door row's arrow triangle: `half = (MENU_ARROW_PIXELS * scale /
/// 2.0).max(1.5)` around `(panel.right - pad - half, band mid-height)`, drawn for each
/// `MenuMark::Door` row when `MenuPopup::arrow != MenuArrow::None`.
const MENU_ARROW_PIXELS: f32 = 7.0;
/// Hover wash amount for a non-disabled row under the pointer: `palette.hover(0.10)`, the same
/// lift as an ordinary caption button under the hand (`src/text/pin_chrome/caption.rs::paint_button`:
/// 0.10 hovered / 0.18 pressed; state-wearing buttons take 0.15 hovered).
const MENU_ROW_HOVER: f32 = 0.10;

/// Side a panel's door-row arrows point to = side the opened flyout sits on; one value for the
/// whole panel (`MenuPopup::arrow`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(crate) enum MenuArrow {
    /// No arrows drawn (`paint_menu_popup_at` skips the arrow pass). Set on flyout panels
    /// (`menu_flyout_from_menu`) and bubble menus (`src/ui/preview_window/pin_bubble.rs::bubble_menu_popup`);
    /// `menu_flyout_tier` never returns it.
    #[default]
    None,
    /// Arrow points right; the flyout panel is placed right of the menu panel.
    Right,
    /// Arrow points left; the flyout panel is placed left of the menu panel.
    Left,
}

/// Placement of one menu panel and its rows, in whatever coordinate space the placer was given
/// (work-area-relative, screen after `menu_popup_shifted`, or window-relative).
pub(crate) struct MenuPopup {
    /// The panel the menu is drawn in.
    pub(crate) panel: RECT,
    /// Y of the top of the first row band: `panel.top + pad` (`menu_popup_from_point`,
    /// `menu_flyout_from_menu`).
    pub(crate) rows_top: i32,
    /// Nominal row height in px (scaled `MENU_ROW_HEIGHT_PIXELS`); a `MenuMark::Separator` band is
    /// half this ([`menu_band_height`]). Read `bands` for actual band heights.
    pub(crate) row_height: i32,
    /// `rows.len() as i32` at placement time, separators included. Propagated through
    /// `menu_popup_shifted`/`menu_flyout_from_menu` and asserted by tests; `menu_row_at` scans
    /// `bands`, not this count.
    pub(crate) rows: i32,
    /// Arrow direction for every `MenuMark::Door` row in this panel, from `menu_flyout_tier`; the
    /// flyout panel carries `MenuArrow::None`. `menu_popup_from_point` always fills it
    /// (`Right`/`Left`) even when no row is a door; only door rows draw an arrow, so a door-less
    /// panel renders none. WHY one side for the whole panel: only one flyout is ever up
    /// (`src/ui/preview_window/pin_menu.rs::refresh_pin_menu`), and an arrow that moved when the
    /// flyout opened would jump under the pointer.
    pub(crate) arrow: MenuArrow,
    /// One band per `rows` entry, in `rows` order (separators included, see [`MenuRowBand`]): read by
    /// `menu_row_at`, `paint_menu_popup_at`, `menu_flyout_from_menu` and `menu_flyout_gap_holds`.
    /// Carried rather than recomputed from `row_height` because separator bands are half height
    /// ([`menu_band_height`]).
    pub(crate) bands: Vec<MenuRowBand>,
}

/// Layout band of one `rows` entry in panel coordinates: vertical extent plus its `rows` index.
///
/// GOTCHA: `menu_bands` emits a band for every entry, including `MenuMark::Separator` (half
/// height) and `MenuRow::disabled` rows; `menu_row_at` returns that index and callers decide
/// (separator or disabled press is a no-op that keeps the menu up; see
/// `src/ui/preview_window/pin_menu.rs::card_menu_press`).
#[derive(Clone, Copy)]
pub(crate) struct MenuRowBand {
    /// Band top y; first band starts at `MenuPopup::rows_top` and each next starts where the
    /// previous ended (`menu_bands`).
    pub(crate) top: i32,
    /// Band height in px: `row_height`, or `(row_height / 2).max(1)` for a `MenuMark::Separator`
    /// ([`menu_band_height`]).
    pub(crate) height: i32,
    /// 0-based index of this band's entry in `rows` (`menu_bands` enumerate index); the value
    /// `menu_row_at` returns and callers pass back as `hover` / `hang_row`.
    pub(crate) answers: usize,
}

/// Kind of row mark; decides marker-column art in `paint_menu_popup_at`, band height in
/// [`menu_band_height`] and what callers do with the row index.
pub(crate) enum MenuMark {
    /// Draws nothing in the marker column.
    None,
    /// `Check(true)` draws the check in the marker column; `Check(false)` draws nothing (no box).
    Check(bool),
    /// Draws the filled disc of the choice in force in the marker column.
    Bullet,
    /// Opens another panel beside this one: draws nothing in the marker column; the arrow at the
    /// right edge (`MenuPopup::arrow != None`) marks it as a door.
    Door,
    /// Rule between two groups of rows: half-height band ([`menu_band_height`]), empty label, skipped
    /// by the row paint loop (no wash/label/mark; a hairline is drawn across the panel in its band
    /// by `paint_menu_popup_at`). GOTCHA: it still gets a `MenuRowBand` whose `answers` index
    /// `menu_row_at` can return; press handlers map it to a no-op that keeps the menu up (e.g.
    /// `src/ui/preview_window/pin_menu.rs::card_menu_press` maps `PinMenuRow::Separator` to `true`).
    Separator,
}

/// One menu row as handed to placement and paint: label, mark and disabled flag; the caller owns
/// what an answered row index means.
pub(crate) struct MenuRow {
    pub(crate) label: String,
    pub(crate) mark: MenuMark,
    /// True for a row still listed at its index but no longer offered (e.g.
    /// `src/ui/preview_window/pin_menu.rs::PinMenuRow::Detach` when `crate::app::detach::is_detached()`):
    /// label/mark/arrow draw in `palette.faded()` and the row gets no hover wash
    /// (`paint_menu_popup_at`).
    ///
    /// CONTRACT: the row keeps its index in `rows` so `menu_row_at`/band indices stay aligned with
    /// the caller's row table; `menu_row_at` still returns its index and press handlers no-op:
    /// `src/ui/preview_window/pin_menu.rs::card_menu_press` re-checks `is_detached()` and keeps the
    /// menu up, `Copy Details` with empty detail stays up
    /// (`src/ui/preview_window/pin_menu.rs::copy_details_row_press`), while
    /// `src/ui/preview_window/pin_bubble.rs::bubble_menu_press` closes its own menu before
    /// `shared_menu_row_press` sees the index.
    pub(crate) disabled: bool,
}

/// Scaled px sizes for one display: `(flyout_room_width, row_height, pad, gap)`.
/// UNIT: each value is `text_paint::scaled(logical_px, DpiScale::from_dpi(dpi).factor())` (rounds,
/// floor 1); `flyout_room_width` is additionally `.max(8).min(width.max(8))` (window-clamped).
/// Only `menu_flyout_tier` reads the room width; `menu_popup_from_point` reads `row_height` + `pad`;
/// `menu_flyout_from_menu` reads `row_height` + `pad` + `gap`.
fn menu_panel_sizes(width: i32, dpi: u32) -> (i32, i32, i32, i32) {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    (
        text_paint::scaled(MENU_PANEL_WIDTH_PIXELS as i32, scale)
            .max(8)
            .min(width.max(8)),
        text_paint::scaled(MENU_ROW_HEIGHT_PIXELS as i32, scale).max(1),
        text_paint::scaled(MENU_PAD_PIXELS as i32, scale).max(0),
        text_paint::scaled(MENU_PANEL_GAP_PIXELS as i32, scale).max(0),
    )
}

/// Measured width of a menu panel (main menu and flyout alike) for `rows` at `dpi`:
/// `max(measured label) + marker_room + pad + right_room`, floored at `scaled(MENU_PANEL_MIN_PIXELS)`
/// and clamped to `width.max(8)` ([`menu_main_panel_width_with`]).
///
/// Measured through `GdiTextMeasurer` (`src/text/pin_chrome/primitives.rs::GdiTextMeasurer`): a
/// pooled per-thread 1x1 `DibSurface` (`SCRATCH_MEASURE_SURFACE`), lazily created and released by
/// `release_scratch_measure_surface`, using `caption_style([0, 0, 0])` (body level, `lang::ui_face`)
/// at the display scale that `paint_menu_popup_at` paints with. If the scratch surface cannot be
/// created, `measure_width` returns 0 and the result falls to the floor (then the window clamp).
fn menu_main_panel_width(rows: &[MenuRow], dpi: u32, width: i32) -> i32 {
    menu_main_panel_width_with(
        rows,
        super::primitives::DpiScale::from_dpi(dpi),
        width,
        &super::primitives::GdiTextMeasurer,
    )
}

/// Same formula as [`menu_main_panel_width`] with injected `DpiScale` and `TextMeasurer`;
/// `pub(super)` deterministic layout seam (no current callers outside this module).
pub(super) fn menu_main_panel_width_with(
    rows: &[MenuRow],
    dpi: super::primitives::DpiScale,
    width: i32,
    measurer: &impl super::primitives::TextMeasurer,
) -> i32 {
    let style = caption_style([0, 0, 0]);
    let label = rows
        .iter()
        .map(|row| measurer.measure_width(&style, &row.label, dpi))
        .max()
        .unwrap_or(0);
    let marker_room = dpi.scaled(MENU_MARKER_ROOM_PIXELS as i32).max(0);
    let pad = dpi.scaled(MENU_PAD_PIXELS as i32).max(0);
    let right_room = dpi.scaled(MENU_PANEL_RIGHT_ROOM_PIXELS as i32).max(0);

    (label + marker_room + pad + right_room)
        .max(dpi.scaled(MENU_PANEL_MIN_PIXELS as i32))
        .min(width.max(8))
}

/// Total row band room: sum of `menu_band_height(row, row_height)` over `rows` (separators half
/// height). `menu_panel_height` uses it; `menu_bands` applies the same `menu_band_height`, so panel
/// height and band stack agree.
fn menu_rows_room(rows: &[MenuRow], row_height: i32) -> i32 {
    rows.iter()
        .map(|row| menu_band_height(row, row_height))
        .sum()
}

/// Band height for one row: `row_height`, or `(row_height / 2).max(1)` for `MenuMark::Separator`.
fn menu_band_height(row: &MenuRow, row_height: i32) -> i32 {
    match row.mark {
        MenuMark::Separator => (row_height / 2).max(1),
        _ => row_height,
    }
}

/// Panel height: `pad * 2 + menu_rows_room(rows, row_height)`, floored at 1.
fn menu_panel_height(rows: &[MenuRow], row_height: i32, pad: i32) -> i32 {
    (pad * 2 + menu_rows_room(rows, row_height)).max(1)
}

/// Lay out one band per entry of `rows` starting at `rows_top`, top to bottom; `height` from
/// `menu_band_height`, `answers` = 0-based index in `rows` (separators included).
fn menu_bands(rows: &[MenuRow], rows_top: i32, row_height: i32) -> Vec<MenuRowBand> {
    let mut top = rows_top;

    rows.iter()
        .enumerate()
        .map(|(index, row)| {
            let band = MenuRowBand {
                top,
                height: menu_band_height(row, row_height),
                answers: index,
            };

            top += band.height;

            band
        })
        .collect()
}

/// Place a menu panel for a right-click at `point` in a `width x height` box. Caller passes the
/// display work area in `src/ui/preview_window/pin_menu.rs::pinned_menu_paint` and shifts the
/// result to screen coordinates with `menu_popup_shifted`.
///
/// Placement: `left = point.0.min(width.saturating_sub(panel_width)).max(0)` and
/// `top = point.1.min(height.saturating_sub(panel_height)).max(0)`: a point past an edge is pulled
/// back only as far as the box demands, and a point at or below 0 clamps to 0. When the box is
/// smaller than the panel, `saturating_sub` yields 0, so the panel is held at the box's `(0, 0)`
/// and may still overflow right/bottom.
///
/// WHY point-anchored: a right-click is a point in the window, not a button; the old
/// button-anchored menu hung off a gear button that no longer exists (see
/// `src/ui/preview_window/pin_menu.rs::open_pin_menu`).
///
/// CONTRACT: width = `menu_main_panel_width(rows, dpi, width)`, height = `menu_panel_height`,
/// bands = `menu_bands(rows, top + pad, row_height)`, `rows = rows.len()`, `arrow` =
/// `menu_flyout_tier`'s answer for this panel. `menu_flyout_from_menu` asks the same tier with the
/// same fixed room, so arrows match the flyout side whether or not the flyout is up. When no side
/// leaves room for a flyout, `menu_flyout_from_menu`'s split branch may narrow/move this panel.
pub(crate) fn menu_popup_from_point(
    point: (i32, i32),
    width: i32,
    height: i32,
    dpi: u32,
    rows: &[MenuRow],
) -> MenuPopup {
    let (_flyout_room, row_height, pad, _gap) = menu_panel_sizes(width, dpi);

    // Panel width comes from the rows' own measurement (menu_main_panel_width), not the fixed
    // flyout room that menu_panel_sizes also returns.
    let panel_width = menu_main_panel_width(rows, dpi, width);

    let panel_height = menu_panel_height(rows, row_height, pad);

    // Hold the panel inside the box: `saturating_sub` is 0 when the box is smaller than the panel,
    // so `min(..).max(0)` puts the panel at 0; negative points clamp to 0 as well.
    let left = point.0.min(width.saturating_sub(panel_width)).max(0);
    let top = point.1.min(height.saturating_sub(panel_height)).max(0);

    let rows_top = top + pad;
    let placed = MenuPopup {
        panel: RECT {
            left,
            top,
            right: left + panel_width,
            bottom: top + panel_height,
        },
        rows_top,
        row_height,
        rows: rows.len() as i32,
        bands: menu_bands(rows, rows_top, row_height),
        arrow: MenuArrow::None,
    };

    // Arrow comes from the same tier the flyout placement asks (menu_flyout_tier); its tuple is
    // `(menu_left, menu_right, flyout_left, arrow)` and only `arrow` is kept here.
    let (_menu_left, _menu_right, _flyout_left, arrow) = menu_flyout_tier(&placed, width, dpi);

    MenuPopup { arrow, ..placed }
}

/// Translate a popup by `(dx, dy)`: shifts `panel` edges, `rows_top` and every band's `top`; keeps
/// `row_height`, `rows`, `arrow` and band heights. Used both ways:
/// `src/ui/preview_window/pin_menu.rs::pinned_menu_paint` adds the work-area origin
/// (`+screen.left/top`) and `src/ui/preview_window/pin_menu_window.rs::render_pin_menu` converts to
/// menu-window coordinates (`-window left/top`).
pub(crate) fn menu_popup_shifted(popup: &MenuPopup, dx: i32, dy: i32) -> MenuPopup {
    let panel = RECT {
        left: popup.panel.left + dx,
        top: popup.panel.top + dy,
        right: popup.panel.right + dx,
        bottom: popup.panel.bottom + dy,
    };

    MenuPopup {
        panel,
        rows_top: popup.rows_top + dy,
        row_height: popup.row_height,
        rows: popup.rows,
        arrow: popup.arrow,
        bands: popup
            .bands
            .iter()
            .map(|band| MenuRowBand {
                top: band.top + dy,
                ..*band
            })
            .collect(),
    }
}

/// Result of [`menu_flyout_from_menu`]: the main menu panel as the tier leaves it plus the flyout
/// panel beside it, both in the caller's coordinate space.
pub(crate) struct MenuFlyout {
    /// Main menu panel. Normally identical to the input `menu.panel`; in `menu_flyout_tier`'s split
    /// branch it becomes `[0, half]` of the width. Vertical fields (`top`, `bottom`, `rows_top`,
    /// `row_height`, `bands`) are copied unchanged. `arrow` is the tier's answer; the flyout's own
    /// `popup.arrow` is `None`.
    pub(crate) menu: MenuPopup,
    /// Flyout panel: right of `menu.panel.right + gap` when the tier chose `Right`, left of
    /// `menu.panel.left - gap` when `Left`; top = hang band top clamped into
    /// `[0, height - flyout_height]`; width = min(side room, `menu_main_panel_width(flyout_rows, ...)`);
    /// `arrow` is `MenuArrow::None`.
    pub(crate) popup: MenuPopup,
}

/// Decide the flyout side and door-arrow direction from the main menu panel alone, against the
/// fixed room `MENU_PANEL_WIDTH_PIXELS` scaled and window-clamped by `menu_panel_sizes`.
///
/// CONTRACT: returns `(menu_left, menu_right, flyout_left, arrow)` using
/// `right_room = width - (menu.panel.right + gap)` (saturating),
/// `left_room = menu.panel.left - gap` (saturating), `floor = scaled(MENU_PANEL_MIN_PIXELS)`:
///
/// 1. `right_room >= room` -> `(menu.left, menu.right, menu.right + gap, Right)`.
/// 2. `left_room >= room` -> `(menu.left, menu.right, menu.left - gap - room, Left)`.
/// 3. `right_room >= left_room && right_room >= floor` -> narrowed right:
///    `(menu.left, menu.right, menu.right + gap, Right)`.
/// 4. `left_room >= floor` -> narrowed left:
///    `(menu.left, menu.right, (menu.left - gap - room).max(0), Left)`.
/// 5. else split: `half = ((width - gap) / 2).max(8).min(width.max(8))`,
///    `(0, half, width - half, Right)`.
///
/// Only branch 5 moves/narrows the menu panel itself (`menu_flyout_from_menu` applies every returned
/// value). `menu_popup_from_point` keeps only `arrow`, so a menu with no flyout up already carries
/// the side the flyout will open on. For `Left`, `menu_flyout_from_menu` recomputes the flyout x
/// from its measured width, ignoring the fixed-room `flyout_left` returned here.
///
/// WHY fixed room: this fn has no flyout rows; a tier based on the flyout's measured width would
/// flip the arrow when the flyout opened. Branch 5 triggers whenever both side rooms are below
/// `floor` (a window narrower than menu panel + 2 * floor + 2 * gap guarantees it; a centered
/// narrow menu can hit it in a wider window), not only when the window is narrower than the menu
/// panel.
fn menu_flyout_tier(menu: &MenuPopup, width: i32, dpi: u32) -> (i32, i32, i32, MenuArrow) {
    let (panel_width, _row_height, _pad, gap) = menu_panel_sizes(width, dpi);

    // Side rooms beside the menu, a gap off each facing edge: holding the fixed room places the
    // flyout whole; holding `floor` narrows it into that side; below `floor` has no side room.
    let left_room = menu.panel.left.saturating_sub(gap);
    let right_room = width.saturating_sub(menu.panel.right + gap);
    // Floor a narrowed flyout needs (`menu_main_panel_width` floors panels at the same value): a
    // side below it falls through to the other side or to the split branch.
    let floor = super::primitives::DpiScale::from_dpi(dpi).scaled(MENU_PANEL_MIN_PIXELS as i32);

    if right_room >= panel_width {
        (
            menu.panel.left,
            menu.panel.right,
            menu.panel.right + gap,
            MenuArrow::Right,
        )
    } else if left_room >= panel_width {
        (
            menu.panel.left,
            menu.panel.right,
            menu.panel.left - gap - panel_width,
            MenuArrow::Left,
        )
    } else if right_room >= left_room && right_room >= floor {
        (
            menu.panel.left,
            menu.panel.right,
            menu.panel.right + gap,
            MenuArrow::Right,
        )
    } else if left_room >= floor {
        (
            menu.panel.left,
            menu.panel.right,
            (menu.panel.left - gap - panel_width).max(0),
            MenuArrow::Left,
        )
    } else {
        // Neither side leaves room for a flyout a hand can read: split the window, menu panel at
        // `[0, half]` and flyout at its right (the only branch that moves/narrows the menu panel).
        let half = ((width - gap) / 2).max(8).min(width.max(8));
        (0, half, width - half, MenuArrow::Right)
    }
}

/// Place the flyout opened from `hang_row` of `menu`, beside the main menu in a `width x height` box.
/// Used for every flyout (`src/ui/preview_window/pin_menu.rs::end_of_file_rows`,
/// `hover_seek_rows`, `pin_mode_seek_rows`).
///
/// Side and arrow come from `menu_flyout_tier(menu, width, dpi)`. Flyout width =
/// `room.min(menu_main_panel_width(flyout_rows, dpi, width))`, where `room` is the space the side
/// leaves: `width - flyout_left` for `Right` (including branch 5's `half`) and `menu.left - gap`
/// for `Left`. For `Left`, `flyout_left = (menu_left - gap - flyout_width).max(0)`, so the measured
/// flyout sits gap-close to the menu instead of at the fixed-room position; for `Right`, the tier's
/// `flyout_left` is kept. Result: a right flyout sits at `menu.right + gap`; a left flyout ends at
/// `menu.left - gap`, or starts at 0 when narrowed to the room.
///
/// Top: band top of the band with `answers == hang_row` (fallback `menu.rows_top`), clamped by
/// `hang_top.min(height.saturating_sub(flyout_height).max(0)).max(0)`: a short box holds the flyout
/// to its bottom, never above 0.
///
/// `MenuFlyout::menu` is the input `menu` with `panel.left/right` replaced by the tier's
/// `(menu_left, menu_right)` and `arrow` set; `rows`, `bands`, `rows_top`, `row_height` unchanged
/// (only branch 5 changes those edges). The flyout popup gets `arrow: MenuArrow::None`, height
/// `menu_panel_height(flyout_rows, ...)`, `rows_top = top + pad`, bands from
/// `menu_bands(flyout_rows, top + pad, row_height)`.
pub(crate) fn menu_flyout_from_menu(
    menu: &MenuPopup,
    width: i32,
    height: i32,
    dpi: u32,
    hang_row: usize,
    flyout_rows: &[MenuRow],
) -> MenuFlyout {
    let (_room, row_height, pad, gap) = menu_panel_sizes(width, dpi);

    // Hang from the row band's top (matched by `answers`); clamp so the flyout bottom fits the box
    // and the top never goes above 0 (short box -> top 0).
    let flyout_height = menu_panel_height(flyout_rows, row_height, pad);
    let hang_top = menu
        .bands
        .iter()
        .find(|band| band.answers == hang_row)
        .map(|band| band.top)
        .unwrap_or(menu.rows_top);
    let top = hang_top
        .min(height.saturating_sub(flyout_height).max(0))
        .max(0);

    // Apply the tier: menu edges and arrow; the flyout is placed beside the menu on the tier's side,
    // narrowed to its side room when the fixed room does not fit.
    let (menu_left, menu_right, flyout_left, arrow) = menu_flyout_tier(menu, width, dpi);
    // Measured flyout width clamped to the side room: right side = `width - flyout_left`; left side
    // = `menu.left - gap`. Keeps the flyout inside the box and off the menu.
    let room = match arrow {
        MenuArrow::Left => menu.panel.left.saturating_sub(gap),
        _ => width.saturating_sub(flyout_left),
    };
    let flyout_width = room.min(menu_main_panel_width(flyout_rows, dpi, width));

    // Left flyout x is recomputed from the measured width so it sits gap-close to the menu (the
    // tier's x is based on the fixed room); clamped to 0, so a brim-full flyout sits at the box's
    // left edge.
    let flyout_left = match arrow {
        MenuArrow::Left => (menu_left - gap - flyout_width).max(0),
        _ => flyout_left,
    };

    MenuFlyout {
        menu: MenuPopup {
            panel: RECT {
                left: menu_left,
                top: menu.panel.top,
                right: menu_right,
                bottom: menu.panel.bottom,
            },
            rows_top: menu.rows_top,
            row_height: menu.row_height,
            rows: menu.rows,
            bands: menu.bands.clone(),
            arrow,
        },
        popup: MenuPopup {
            panel: RECT {
                left: flyout_left,
                top,
                right: flyout_left + flyout_width,
                bottom: top + flyout_height,
            },
            rows_top: top + pad,
            row_height,
            rows: flyout_rows.len() as i32,
            bands: menu_bands(flyout_rows, top + pad, row_height),
            arrow: MenuArrow::None,
        },
    }
}

/// Whether `(x, y)` lies in the crossing gap between the `menu` and `flyout` panels: keeps a flyout
/// up while the pointer travels from its door row to the flyout
/// (`src/ui/preview_window/pin_menu.rs::refresh_pin_menu`).
///
/// CONTRACT: inclusive bounds. Horizontal: `[menu.right, flyout.left]` when
/// `flyout.left >= menu.right`, else `[flyout.right, menu.left]` (overlapping panels yield an
/// inverted range, so false). Vertical: `[min(flyout.top, hang band top), max(flyout.bottom, hang
/// band bottom)]`. `hang_row` is matched against `MenuRowBand::answers`; no matching band falls
/// back to `(menu.rows_top, menu.rows_top)`.
pub(crate) fn menu_flyout_gap_holds(
    menu: &MenuPopup,
    flyout: &MenuPopup,
    hang_row: usize,
    x: i32,
    y: i32,
) -> bool {
    let (left, right) = if flyout.panel.left >= menu.panel.right {
        (menu.panel.right, flyout.panel.left)
    } else {
        (flyout.panel.right, menu.panel.left)
    };

    let (hang_top, hang_bottom) = menu
        .bands
        .iter()
        .find(|band| band.answers == hang_row)
        .map(|band| (band.top, band.top + band.height))
        .unwrap_or((menu.rows_top, menu.rows_top));
    let top = flyout.panel.top.min(hang_top);
    let bottom = flyout.panel.bottom.max(hang_bottom);

    x >= left && x <= right && y >= top && y <= bottom
}

/// Row index (`MenuRowBand::answers`) for a point in a menu panel, or `None`.
/// CONTRACT: `x` in `[panel.left, panel.right)`, `y` in a band's `[top, top + height)`; the pads
/// above/below the bands and anything outside the panel return `None`. Ignores `MenuRow::disabled`
/// and `MenuMark::Separator` — both still return their index; callers map the index to their own row
/// table and decide what it means (`src/ui/preview_window/pin_menu.rs::card_menu_press`,
/// `src/ui/preview_window/pin_bubble.rs::bubble_menu_press`).
pub(crate) fn menu_row_at(popup: &MenuPopup, x: i32, y: i32) -> Option<usize> {
    if x < popup.panel.left || x >= popup.panel.right {
        return None;
    }

    popup
        .bands
        .iter()
        .find(|band| y >= band.top && y < band.top + band.height)
        .map(|band| band.answers)
}

/// Paint a menu panel into the window's pixels over what is behind it: shadow, panel, hairline,
/// per-row wash, separator hairlines, labels, marks and door arrows.
///
/// ORDER: shadow (black 0.32 rect offset down by scaled `MENU_SHADOW_PIXELS`, radius scaled
/// `MENU_RADIUS`), flat panel `palette.hover(0.0)`, hairline `palette.hover(0.15)` 1 px scaled; then
/// per row in `bands` order: separator row -> hairline only (`continue`); other rows -> wash
/// (`MENU_ROW_HOVER`) -> GDI label run -> mark; door arrows last, only for `MenuMark::Door` rows and
/// only when `popup.arrow != MenuArrow::None`.
///
/// GDI labels are drawn into the caller's blanked `DibSurface` via `RunPainter` (`ETO_OPAQUE` fills
/// the whole label box), the box alpha is sealed to 255, then `super::bubble::composite_text_into`
/// composites over `panel` — same road as `src/text/pin_chrome/bubble.rs::paint_tooltip`, because
/// GDI writes no alpha (`src/text/pin_chrome.rs` module doc).
///
/// CONTRACT: `hover` is a `rows` index (`MenuRowBand::answers`), stored per tick by
/// `src/ui/preview_window/pin_menu.rs::refresh_pin_menu` into `pin.menu.hover_main` and passed
/// through `PinMenuPaint::hover`; only a non-disabled row matching `hover` is washed. `rows` and
/// `popup.bands` are zipped positionally, so they must be the same list in the same order.
/// This entry uses a whole-window surface (`surface_origin == (0, 0)`); for a panel-sized surface
/// use [`paint_menu_popup_at`].
#[allow(clippy::too_many_arguments)] // WHY: distinct per-paint inputs; a params struct would be single-call boilerplate.
pub(crate) fn paint_menu_popup(
    buffer: &mut [u8],
    width: i32,
    palette: &ChromePalette,
    popup: &MenuPopup,
    rows: &[MenuRow],
    hover: Option<usize>,
    surface: &DibSurface,
    scale: f32,
) {
    paint_menu_popup_at(
        buffer,
        width,
        palette,
        popup,
        rows,
        hover,
        surface,
        scale,
        (0, 0),
    );
}

/// [`paint_menu_popup`] with `surface_origin`: the `(x, y)` of the surface's top-left in the
/// window's own coordinates, for a `DibSurface` sized to the panel rather than the whole window
/// (`src/ui/preview_window/pin_bubble.rs::render_pin_bubble` passes `(panel.left, panel.top)`).
/// Label boxes are translated by `-surface_origin` for `RunPainter`, and `composite_text_into`
/// clips `panel` against the surface rect; whole-window callers pass `(0, 0)`.
#[allow(clippy::too_many_arguments)] // WHY: distinct per-paint inputs; a params struct would be single-call boilerplate.
pub(crate) fn paint_menu_popup_at(
    buffer: &mut [u8],
    width: i32,
    palette: &ChromePalette,
    popup: &MenuPopup,
    rows: &[MenuRow],
    hover: Option<usize>,
    surface: &DibSurface,
    scale: f32,
    surface_origin: (i32, i32),
) {
    let panel = popup.panel;
    if panel.right <= panel.left || panel.bottom <= panel.top || rows.is_empty() {
        return;
    }

    let radius = (MENU_RADIUS * scale).max(1.0);
    let shadow = (MENU_SHADOW_PIXELS * scale).round().max(1.0) as i32;

    // Tooltip-like chrome (see src/text/pin_chrome/bubble.rs::paint_tooltip): black 0.32 shadow
    // offset down by `shadow`, flat panel `palette.hover(0.0)` (labels are flat ink over it), and a
    // 1 px scaled `palette.hover(0.15)` hairline (subtler than the tooltip's 0.30).
    fill_round_rect(
        buffer,
        width,
        RECT {
            left: panel.left,
            top: panel.top + shadow,
            right: panel.right,
            bottom: panel.bottom + shadow,
        },
        radius,
        [0, 0, 0],
        [0, 0, 0],
        0.32,
    );
    fill_round_rect(
        buffer,
        width,
        panel,
        radius,
        palette.hover(0.0),
        palette.hover(0.0),
        1.0,
    );
    stroke_round_rect(
        buffer,
        width,
        panel,
        radius,
        (1.0 * scale).round().max(1.0),
        palette.hover(0.15),
        1.0,
    );

    let pad = text_paint::scaled(MENU_PAD_PIXELS as i32, scale).max(0);
    let marker_room = text_paint::scaled(MENU_MARKER_ROOM_PIXELS as i32, scale).max(0);
    let label_left = panel.left + pad + marker_room;
    let marker = panel.left as f32 + pad as f32 + marker_room as f32 / 2.0;
    let marker_radius = (MENU_MARKER_RADIUS_PIXELS * scale).max(0.5);

    let style = caption_style(palette.foreground);
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );

    // Row colours: `base` = panel page when not hovered, `wash` = caption-button hover lift
    // (`MENU_ROW_HOVER`). The label's GDI background is set to the row colour so the composited run
    // blends with the wash instead of punching the page colour through.
    let base = palette.hover(0.0);
    let wash = palette.hover(MENU_ROW_HOVER);

    // Label box per row: vertically centred using the body font cell height (`cell`); x starts
    // after pad + marker column; right edge clipped at `panel.right - pad` so a too-long label is
    // cut by the GDI run box rather than drawn past the panel.
    let mut boxes = Vec::with_capacity(rows.len());
    let mut painter = text_paint::RunPainter::new(surface, scale);
    for (row, band) in rows.iter().zip(&popup.bands) {
        // Separator row: no wash/label/mark; draws the group hairline at band mid-height from
        // `panel.left + pad` to `panel.right - pad` in `palette.hover(0.15)` and skips the row.
        if matches!(row.mark, MenuMark::Separator) {
            let middle = band.top as f32 + (band.height / 2) as f32 + 0.5;
            stroke_segment(
                buffer,
                width,
                ((panel.left + pad) as f32, middle),
                ((panel.right - pad) as f32, middle),
                (1.0 * scale).round().max(1.0),
                palette.hover(0.15),
                1.0,
            );
            continue;
        }

        // Wash only a non-disabled row whose `answers` index matches `hover`; drawn before the
        // label/mark/arrow so all three read over it. Disabled rows are never washed.
        let washed = !row.disabled && hover == Some(band.answers);
        if washed {
            fill_box(
                buffer,
                width,
                RECT {
                    left: panel.left,
                    top: band.top,
                    right: panel.right,
                    bottom: band.top + band.height,
                },
                wash,
                1.0,
            );
        }

        // One ink per row: `palette.faded()` when disabled, else `palette.foreground`; reused for
        // label, mark and (below) arrow.
        let ink = if row.disabled {
            palette.faded()
        } else {
            palette.foreground
        };

        let top = band.top + ((band.height - cell) / 2).max(0);
        let measured = measure_text(surface, &style, &row.label, scale);
        let box_ = RECT {
            left: label_left,
            top,
            right: (label_left + measured.max(0)).min(panel.right - pad),
            bottom: (top + cell).min(panel.bottom),
        };

        // Label GDI run: background = row colour (`wash`/`base`). `local_box` translates the box
        // into surface coordinates (`-surface_origin`), needed for a panel-sized surface
        // (`paint_menu_popup_at` with non-zero origin).
        let local_box = RECT {
            left: box_.left - surface_origin.0,
            top: box_.top - surface_origin.1,
            right: box_.right - surface_origin.0,
            bottom: box_.bottom - surface_origin.1,
        };
        painter.draw(
            &row.label,
            local_box.left,
            local_box,
            &style,
            ink,
            if washed { wash } else { base },
        );

        // Mark in the marker column (`marker` x, band mid-height + 0.5 px), drawn straight into the
        // buffer (not GDI) over the wash/panel; disabled rows use the same faded ink via `ink`.
        let row_middle = band.top as f32 + (band.height / 2) as f32 + 0.5;
        match row.mark {
            MenuMark::None => {}
            MenuMark::Check(true) => {
                paint_menu_check(buffer, width, marker, row_middle, scale, ink)
            }
            // Check(false): nothing drawn (no empty box).
            MenuMark::Check(false) => {}
            MenuMark::Bullet => {
                fill_disc(buffer, width, marker, row_middle, marker_radius, ink, 1.0)
            }
            // Door: nothing in the marker column; arrow drawn in the later pass.
            MenuMark::Door => {}
            // Separator: already handled above (continue); kept for exhaustiveness.
            MenuMark::Separator => {}
        }

        boxes.push(local_box);
    }

    // Door arrows, one per `MenuMark::Door` row when `popup.arrow != None`: triangle centred at
    // `(panel.right - pad - half, band mid-height + 0.5)`, `half = (MENU_ARROW_PIXELS * scale /
    // 2.0).max(1.5)`; `Right` apex at `center_x + half`, `Left` apex at `center_x - half`; faded ink
    // when the row is disabled. Drawn whenever the menu is up, not only while the flyout is.
    if popup.arrow != MenuArrow::None {
        for (row, band) in rows.iter().zip(&popup.bands) {
            if !matches!(row.mark, MenuMark::Door) {
                continue;
            }

            let center_y = band.top as f32 + (band.height / 2) as f32 + 0.5;
            let half = (MENU_ARROW_PIXELS * scale / 2.0).max(1.5);
            let center_x = panel.right as f32 - pad as f32 - half;
            let points: [(f32, f32); 3] = match popup.arrow {
                MenuArrow::Right => [
                    (center_x - half, center_y - half),
                    (center_x - half, center_y + half),
                    (center_x + half, center_y),
                ],
                MenuArrow::Left => [
                    (center_x + half, center_y - half),
                    (center_x + half, center_y + half),
                    (center_x - half, center_y),
                ],
                MenuArrow::None => [(0.0, 0.0); 3],
            };
            fill_polygon(
                buffer,
                width,
                &points,
                if row.disabled {
                    palette.faded()
                } else {
                    palette.foreground
                },
                1.0,
            );
        }
    }

    // SAFETY: no GDI call runs while `pixels` is live (the loop below is pure memory writes); the
    // slice length `surface.width * surface.height * 4` matches the BGRA DIB buffer returned by
    // `surface_pixels` (`src/text/pin_chrome/primitives.rs::surface_pixels`), and the slice ends
    // before `composite_text_into` below.
    //
    // GDI leaves alpha 0 for everything it draws (`src/text/pin_chrome.rs` module doc) and a run is
    // drawn over its whole box (`ETO_OPAQUE`), so seal each label box's alpha to 255 on the surface
    // (clamped to surface bounds) — same sealing as `bubble::paint_tooltip`.
    let pixels = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };
    for box_ in &boxes {
        for y in box_.top.max(0)..box_.bottom.min(surface.height as i32) {
            for x in box_.left.max(0)..box_.right.min(surface.width as i32) {
                pixels[(y as usize * surface.width as usize + x as usize) * 4 + 3] = 255;
            }
        }
    }

    // Composite the sealed label runs from the blanked surface onto the buffer inside `panel`
    // (clipped to the surface rect via `surface_origin`); the surface's blank remainder has alpha 0
    // and is skipped by `bubble::composite_text_into`.
    composite_text_into(surface, buffer, width, panel, surface_origin);
}

/// Draw a check mark in the marker column at `(center_x, center_y)` in `ink`.
///
/// Two `stroke_segment` arms in `stroke = text_paint::scaled(1, scale)` px:
/// `(center_x - third, center_y)` -> `(center_x, center_y + third)` -> `(center_x + third,
/// center_y - third)`, where `third = side / 3.0` and `side = (MENU_CHECK_PIXELS * scale).round()
/// .max(5.0)`. Caption glyphs use the thicker `GLYPH_STROKE_PIXELS` 1.4 px
/// (`src/text/pin_chrome/caption.rs::paint_glyph`). No box: `Check(false)` draws nothing.
fn paint_menu_check(
    buffer: &mut [u8],
    width: i32,
    center_x: f32,
    center_y: f32,
    scale: f32,
    ink: [u8; 3],
) {
    let side = (MENU_CHECK_PIXELS * scale).round().max(5.0);
    let third = side / 3.0;
    let stroke = text_paint::scaled(1, scale) as f32;

    stroke_segment(
        buffer,
        width,
        (center_x - third, center_y),
        (center_x, center_y + third),
        stroke,
        ink,
        1.0,
    );
    stroke_segment(
        buffer,
        width,
        (center_x, center_y + third),
        (center_x + third, center_y - third),
        stroke,
        ink,
        1.0,
    );
}
