//! Placement for previews and pinned windows: display room, mouse and keyboard preview boxes,
//! clearance keeping a preview off item text and the pointer, the hover loader target, and the
//! pinned-window clamp.

use super::*;

/// Placement of one preview, in screen pixels: top-left `pos_x`/`pos_y`, the room the placement
/// allows (`max_width`/`max_height`), and the scaled size taken inside it (`preview_w`/`preview_h`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct PreviewLayout {
    pub(super) pos_x: i32,
    pub(super) pos_y: i32,
    pub(super) max_width: u32,
    pub(super) max_height: u32,
    pub(super) preview_w: u32,
    pub(super) preview_h: u32,
}

/// Display work area in screen pixels. Derives `PartialEq`/`Eq`/`Debug` so placement tests can
/// compare and print rectangles (`src/ui/preview_window/displays.rs`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct ScreenBounds {
    pub(super) left: i32,
    pub(super) top: i32,
    pub(super) right: i32,
    pub(super) bottom: i32,
}

impl ScreenBounds {
    pub(super) fn width(self) -> i32 {
        self.right - self.left
    }

    pub(super) fn height(self) -> i32 {
        self.bottom - self.top
    }

    /// Room the display has, `(width, height)` in physical pixels, each `>= 1`.
    ///
    /// CONTRACT: `PendingLoad::room` takes this, not the hover layout's own box: an ImageMagick
    /// picture is developed at the size it will be shown at, so a smaller room caps it for good.
    /// Every placement mode takes its room out of this work area.
    pub(super) fn room(self) -> (u32, u32) {
        (
            (self.right - self.left).max(1) as u32,
            (self.bottom - self.top).max(1) as u32,
        )
    }

    /// The same room as a screen box `(left, top, right, bottom)`; sizing functions measure into
    /// the room and ignore where it stands (see `scale_dimensions`).
    pub(super) fn region(self) -> ScreenRegion {
        (self.left, self.top, self.right, self.bottom)
    }
}

/// Where the pointer is, in screen coordinates.
pub(super) fn cursor_position() -> Option<POINT> {
    let mut point = POINT::default();
    unsafe { GetCursorPos(&mut point) }.ok()?;
    Some(point)
}

/// Top edge centering a `height`-tall preview on `center`, clamped into `bounds`: never above
/// `bounds.top`, and bottom never past `bounds.bottom` unless the preview is taller than the
/// display (then top pins to `bounds.top`).
pub(super) fn centered_top(center: i32, height: i32, bounds: ScreenBounds) -> i32 {
    let lowest = (bounds.bottom - height).max(bounds.top);
    (center - height / 2).clamp(bounds.top, lowest)
}

/// Left edge centering a `width`-wide preview on `center`, clamped into `bounds` by the same rule
/// as `centered_top`.
pub(super) fn centered_left(center: i32, width: i32, bounds: ScreenBounds) -> i32 {
    let rightmost = (bounds.right - width).max(bounds.left);
    (center - width / 2).clamp(bounds.left, rightmost)
}

/// UNIT: logical pixels, scaled via `logical_px`. Minimum room a way out of the text must offer
/// when it would shrink the preview; below it that way out is skipped (`avoiding_text`), since a
/// preview squeezed into a sliver says less than one left over the name.
pub(super) const MIN_AVOID_ROOM_PIXELS: f32 = 64.0;

/// What `avoiding_text` keeps clear of, how far, and (for mouse hovers) the pointer a candidate
/// must not cover.
pub(super) struct Clearance {
    /// Region the `Avoid` setting measured off the item (`AvoidRegion::text` or
    /// `AvoidRegion::column`), or `None` when the setting is off, no item resolved, or the hover was
    /// synthesized; `None` leaves the layout untouched (`avoiding_text`). See
    /// `src/shell/explorer_hook/views.rs::HoveredItem::avoid_box` for the mode-to-region mapping.
    pub(super) text: Option<AvoidRegion>,
    /// Gap kept between the preview and `text`, in physical pixels of the target display: mouse
    /// placements pass `logical_px(dpi, POINTER_STANDOFF_PIXELS)`, keyboard placements
    /// `logical_px(dpi, KEYBOARD_GAP_PIXELS)`.
    pub(super) gap: i32,
    /// Pointer position `(x, y)` in screen pixels for a mouse placement; `None` for keyboard
    /// placements. GOTCHA: a mouse preview is dismissed when the pointer touches it unless a hold
    /// region covers it (`preview_pointer_hold`), so a way out under the pointer blinks as it is
    /// re-shown. `avoiding_text` therefore ranks a pointer-clear candidate above any covering one
    /// and takes a covering candidate only when no clear one exists. Keyboard previews may cover a
    /// parked pointer (`src/shell/explorer_hook/main_loop.rs`).
    pub(super) cursor: Option<(i32, i32)>,
}

/// Move a preview off the region `clearance.text` names (`Avoid` setting), staying inside
/// `bounds` and preferring a way out that does not cover `clearance.cursor`.
///
/// Candidate ways out sit `gap` past the region's right edge, left edge, bottom and top, each with
/// `room` = work-area span from its anchor to that side's edge. Ranked by: (1) clear of `cursor`,
/// (2) clear of a view column, (3) largest preview area (`preview_w * preview_h`), (4) shortest
/// Manhattan step from `(layout.pos_x, layout.pos_y)`. A candidate is skipped when its `room <= 0`,
/// `scale_dimensions` yields zero, or it shrinks the preview on the constrained axis and
/// `room < logical_px(dpi, MIN_AVOID_ROOM_PIXELS)`. Only that axis is capped by `room` (never
/// enlarged), so a moved preview stays on the display. CONTRACT: if no candidate is usable the
/// input layout is returned unchanged.
///
/// A column (`AvoidRegion::column`, set for `FilenameColumn`/`Details` on a view that draws
/// columns) spans every row, so it is treated as overlapping the full work-area height. Side
/// candidates are clear of a column by construction; over/under candidates keep the old `pos_x`
/// and count as clear only if their (possibly narrowed) horizontal span stays outside the column.
/// Any usable side candidate therefore beats a non-clear over/under; if no usable candidate
/// exists at all, the input layout is returned unchanged.
pub(super) fn avoiding_text(
    layout: PreviewLayout,
    orig_dims: (u32, u32),
    preview_scale: PreviewScale,
    clearance: Clearance,
    bounds: ScreenBounds,
    dpi: u32,
) -> PreviewLayout {
    let Clearance { text, gap, cursor } = clearance;
    let Some(AvoidRegion { region, column }) = text else {
        return layout;
    };
    let (text_left, text_top, text_right, text_bottom) = region;

    let (left, top) = (layout.pos_x, layout.pos_y);
    let (width, height) = (layout.preview_w as i32, layout.preview_h as i32);
    let min_room = logical_px(dpi, MIN_AVOID_ROOM_PIXELS);

    // Vertical span tested by `covers_text`: the region's own box for item text, or the full
    // work-area height for a column (every row draws text in it, so any horizontal overlap is
    // over the column wherever the preview sits vertically).
    let (block_top, block_bottom) = match column {
        true => (bounds.top, bounds.bottom),
        false => (text_top, text_bottom),
    };

    let covers_text = left < text_right
        && left + width > text_left
        && top < block_bottom
        && top + height > block_top;
    if !covers_text {
        return layout;
    }

    // Candidate anchors, each `gap` outside the region: past its right edge, before its left,
    // below and above it. Over/under anchors use the region's own top/bottom (the measured row
    // for a column).
    let past_right = text_right + gap;
    let before_left = text_left - gap;
    let under = text_bottom + gap;
    let over = text_top - gap;

    // `(room, along_width, anchor, far_edge)`: `room` is the work-area span from the anchor to
    // that side's edge; right/down steps grow from the anchor (near edge), left/up steps end at the
    // anchor (far edge).
    let ways_out = [
        (bounds.right - past_right, true, past_right, false),
        (before_left - bounds.left, true, before_left, true),
        (bounds.bottom - under, false, under, false),
        (over - bounds.top, false, over, true),
    ];

    // Ranked by `(clear_of_cursor, clear_of_column, area, step)`; see `avoiding_text`.
    let mut best: Option<(bool, bool, i64, i32, PreviewLayout)> = None;
    for (room, along_width, anchor, far_edge) in ways_out {
        let room = room.max(0);

        // `room` caps only the constrained axis; the other keeps `layout.max_*`, so the move
        // never enlarges the preview.
        let (max_width, max_height) = if along_width {
            (room.min(layout.max_width as i32) as u32, layout.max_height)
        } else {
            (layout.max_width, room.min(layout.max_height as i32) as u32)
        };
        if max_width == 0 || max_height == 0 {
            continue;
        }

        let (preview_w, preview_h) = scale_dimensions(
            orig_dims.0,
            orig_dims.1,
            max_width,
            max_height,
            preview_scale,
        );
        if preview_w == 0 || preview_h == 0 {
            continue;
        }

        // A shrinking way out needs `room >= min_room`; a non-shrinking one is kept at any room.
        let natural_size = if along_width { width } else { height };
        let size_there = if along_width {
            preview_w as i32
        } else {
            preview_h as i32
        };
        if size_there < natural_size && room < min_room {
            continue;
        }

        let placement = PreviewLayout {
            pos_x: if along_width {
                if far_edge {
                    anchor - preview_w as i32
                } else {
                    anchor
                }
            } else {
                left
            },
            pos_y: if along_width {
                top
            } else if far_edge {
                anchor - preview_h as i32
            } else {
                anchor
            },
            max_width,
            max_height,
            preview_w,
            preview_h,
        };

        // Only a column can fail this: side steps are clear by construction; over/under keep
        // `pos_x`, so they are clear only if the (possibly narrowed) span falls outside the column.
        // Always `true` for item text and does no ranking there.
        let clear_of_column = !column
            || placement.pos_x >= text_right
            || placement.pos_x + preview_w as i32 <= text_left;

        // Candidates that fit the preview as-is offer the same area, so step breaks their tie;
        // shrinking candidates compare by resulting area.
        let clear_of_cursor = cursor.is_none_or(|(x, y)| {
            !box_holds(
                x,
                y,
                (
                    placement.pos_x,
                    placement.pos_y,
                    placement.pos_x + preview_w as i32,
                    placement.pos_y + preview_h as i32,
                ),
            )
        });
        let area = preview_w as i64 * preview_h as i64;
        let step = (placement.pos_x - left).abs() + (placement.pos_y - top).abs();
        let better = match &best {
            Some((best_clear, best_column, best_area, best_step, _)) => {
                if clear_of_cursor != *best_clear {
                    clear_of_cursor
                } else if clear_of_column != *best_column {
                    clear_of_column
                } else {
                    area > *best_area || (area == *best_area && step < *best_step)
                }
            }
            None => true,
        };
        if better {
            best = Some((clear_of_cursor, clear_of_column, area, step, placement));
        }
    }

    match best {
        Some((_, _, _, _, placement)) => placement,
        None => layout,
    }
}

/// UNIT: logical pixels, scaled via `logical_px`. Standoff between the pointer and a mouse
/// preview (and its `Avoid` gap); also the offset of the waiting spinner's corner
/// (`compute_mouse_layout`). The spinner is a preview window carrying an arc, so the pointer is
/// kept off it.
pub(super) const POINTER_STANDOFF_PIXELS: f32 = 20.0;

/// Mouse-hover placement in screen coordinates; `bounds` is the pointer display's work area and
/// `dpi` its effective DPI (scales the logical margins). `placement` is the `HoverPlacement`
/// stored on a pending load for re-placement while the pointer moves.
///
/// Branches, in order:
/// 1. `bypass_placement && !at_the_pointer_corner`: ignore position mode and `Avoid`; fit to the
///    cursor-free work-area half-plane yielding the largest preview. Ties prefer a horizontal
///    side, then larger primary-axis room, then right over left and below over above.
/// 2. `follow_cursor || at_the_pointer_corner`: pick the quadrant (BR, BL, TR, TL, first on a
///    tie) with the largest `scale_in_room`, anchor `offset` from the pointer on that side.
///    `at_the_pointer_corner` (waiting spinner) returns before `avoiding_text`: it stays at the
///    hand's corner and does not step off item text.
/// 3. otherwise (`Best Position`): wider pointer side (left only if `left_scale > right_scale`
///    and `left_width > 0`, else right), full work-area height, vertically centered on the
///    pointer's line.
///
/// Branches 2 (non-spinner) and 3 finish through `avoiding_text` with `gap = offset` and
/// `cursor = Some((cursor_x, cursor_y))`.
pub(super) fn compute_mouse_layout(
    cursor_x: i32,
    cursor_y: i32,
    placement: HoverPlacement,
    bounds: ScreenBounds,
    dpi: u32,
) -> Option<PreviewLayout> {
    let HoverPlacement {
        orig_dims,
        avoid,
        follow_cursor,
        bypass_placement,
        preview_scale,
        at_the_pointer_corner,
    } = placement;

    let offset = logical_px(dpi, POINTER_STANDOFF_PIXELS);
    let (orig_w, orig_h) = (orig_dims.0 as i32, orig_dims.1 as i32);

    if bypass_placement && !at_the_pointer_corner {
        let work_w = bounds.width();
        let work_h = bounds.height();
        if orig_w <= 0 || orig_h <= 0 || work_w <= 0 || work_h <= 0 {
            return None;
        }
        let target_scale = scale_in_room(
            work_w as f32,
            work_h as f32,
            orig_w as f32,
            orig_h as f32,
            preview_scale,
        );
        if target_scale <= 0.0 {
            return None;
        }

        // Four cursor-free half-planes clipped to the work area, each at least `offset` from the
        // pointer on its split axis; tuple = `(avail_w, avail_h, is_horizontal, kind)` with kind
        // 0=right, 1=left, 2=below, 3=above.
        let right_left = (cursor_x + offset).max(bounds.left);
        let left_right = (cursor_x - offset).min(bounds.right);
        let below_top = (cursor_y + offset).max(bounds.top);
        let above_bottom = (cursor_y - offset).min(bounds.bottom);

        let planes = [
            (bounds.right - right_left, work_h, true, 0u8),
            (left_right - bounds.left, work_h, true, 1u8),
            (work_w, bounds.bottom - below_top, false, 2u8),
            (work_w, above_bottom - bounds.top, false, 3u8),
        ];

        // Rank = (preview area, horizontal preferred, primary-axis room); exact ties keep array
        // order (right, left, below, above).
        struct Candidate {
            rank: (u64, bool, i32),
            kind: u8,
            w: u32,
            h: u32,
            max_w: u32,
            max_h: u32,
        }
        let mut best: Option<Candidate> = None;
        for (avail_w, avail_h, is_horizontal, kind) in planes {
            if avail_w <= 0 || avail_h <= 0 {
                continue;
            }
            let plane_fit = (avail_w as f32 / orig_w as f32).min(avail_h as f32 / orig_h as f32);
            let eff_scale = target_scale.min(plane_fit);
            if eff_scale <= 0.0 {
                continue;
            }
            let w = (orig_w as f32 * eff_scale)
                .round()
                .clamp(1.0, avail_w as f32) as u32;
            let h = (orig_h as f32 * eff_scale)
                .round()
                .clamp(1.0, avail_h as f32) as u32;
            let area = w as u64 * h as u64;
            let primary_room = if is_horizontal { avail_w } else { avail_h };
            let rank = (area, is_horizontal, primary_room);

            if best.as_ref().is_none_or(|b| rank > b.rank) {
                best = Some(Candidate {
                    rank,
                    kind,
                    w,
                    h,
                    max_w: avail_w as u32,
                    max_h: avail_h as u32,
                });
            }
        }

        let Candidate {
            kind,
            w: preview_w,
            h: preview_h,
            max_w: max_width,
            max_h: max_height,
            ..
        } = best?;
        let (pos_x, pos_y) = match kind {
            0 => (right_left, centered_top(cursor_y, preview_h as i32, bounds)),
            1 => (
                left_right - preview_w as i32,
                centered_top(cursor_y, preview_h as i32, bounds),
            ),
            2 => (centered_left(cursor_x, preview_w as i32, bounds), below_top),
            _ => (
                centered_left(cursor_x, preview_w as i32, bounds),
                above_bottom - preview_h as i32,
            ),
        };

        return Some(PreviewLayout {
            pos_x,
            pos_y,
            max_width,
            max_height,
            preview_w,
            preview_h,
        });
    }

    if follow_cursor || at_the_pointer_corner {
        let quadrants = [
            (
                bounds.right - cursor_x - offset,
                bounds.bottom - cursor_y - offset,
                cursor_x + offset,
                cursor_y + offset,
            ), // BR
            (
                cursor_x - bounds.left - offset,
                bounds.bottom - cursor_y - offset,
                bounds.left,
                cursor_y + offset,
            ), // BL
            (
                bounds.right - cursor_x - offset,
                cursor_y - bounds.top - offset,
                cursor_x + offset,
                bounds.top,
            ), // TR
            (
                cursor_x - bounds.left - offset,
                cursor_y - bounds.top - offset,
                bounds.left,
                bounds.top,
            ), // TL
        ];

        let mut best_quadrant = 0;
        let mut best_scale: f32 = 0.0;

        for (i, &(avail_w, avail_h, _, _)) in quadrants.iter().enumerate() {
            if avail_w <= 0 || avail_h <= 0 {
                continue;
            }
            let scale = scale_in_room(
                avail_w as f32,
                avail_h as f32,
                orig_w as f32,
                orig_h as f32,
                preview_scale,
            );
            if scale > best_scale {
                best_scale = scale;
                best_quadrant = i;
            }
        }

        if best_scale <= 0.0 {
            return None;
        }

        let (avail_w, avail_h, _, _) = quadrants[best_quadrant];
        let max_width = avail_w.max(1) as u32;
        let max_height = avail_h.max(1) as u32;

        let (preview_w, preview_h) = scale_dimensions(
            orig_dims.0,
            orig_dims.1,
            max_width,
            max_height,
            preview_scale,
        );
        let media_width = preview_w as i32;
        let media_height = preview_h as i32;

        if media_width <= 0 || media_height <= 0 {
            return None;
        }

        let (pos_x, pos_y) = match best_quadrant {
            0 => (cursor_x + offset, cursor_y + offset),
            1 => (cursor_x - offset - media_width, cursor_y + offset),
            2 => (cursor_x + offset, cursor_y - offset - media_height),
            3 => (
                cursor_x - offset - media_width,
                cursor_y - offset - media_height,
            ),
            _ => (cursor_x + offset, cursor_y + offset),
        };

        let layout = PreviewLayout {
            pos_x,
            pos_y,
            max_width,
            max_height,
            preview_w,
            preview_h,
        };

        // Spinner placement returns before `avoiding_text`: it stays at the pointer's corner
        // rather than stepping off the hovered name.
        if at_the_pointer_corner {
            return Some(layout);
        }

        Some(avoiding_text(
            layout,
            orig_dims,
            preview_scale,
            Clearance {
                text: avoid,
                gap: offset,
                cursor: Some((cursor_x, cursor_y)),
            },
            bounds,
            dpi,
        ))
    } else {
        let left_width = cursor_x - bounds.left - offset;
        let right_width = bounds.right - cursor_x - offset;
        let full_height = bounds.height();

        let left_scale = scale_in_room(
            left_width as f32,
            full_height as f32,
            orig_w as f32,
            orig_h as f32,
            preview_scale,
        );
        let right_scale = scale_in_room(
            right_width as f32,
            full_height as f32,
            orig_w as f32,
            orig_h as f32,
            preview_scale,
        );

        let (use_left, max_width, max_height) = if left_scale > right_scale && left_width > 0 {
            (true, left_width.max(1) as u32, full_height as u32)
        } else if right_width > 0 {
            (false, right_width.max(1) as u32, full_height as u32)
        } else {
            return None;
        };

        let (preview_w, preview_h) = scale_dimensions(
            orig_dims.0,
            orig_dims.1,
            max_width,
            max_height,
            preview_scale,
        );
        let media_width = preview_w as i32;
        let media_height = preview_h as i32;

        if media_width <= 0 || media_height <= 0 {
            return None;
        }

        let pos_x = if use_left {
            cursor_x - offset - media_width
        } else {
            cursor_x + offset
        };
        // Center vertically on the pointer's line, not the display's (a pointer near the top would
        // otherwise put most of the preview below it); `centered_top` clamps to the work area.
        let pos_y = centered_top(cursor_y, media_height, bounds);

        let layout = PreviewLayout {
            pos_x,
            pos_y,
            max_width,
            max_height,
            preview_w,
            preview_h,
        };

        Some(avoiding_text(
            layout,
            orig_dims,
            preview_scale,
            Clearance {
                text: avoid,
                gap: offset,
                cursor: Some((cursor_x, cursor_y)),
            },
            bounds,
            dpi,
        ))
    }
}

/// UNIT: logical pixels, scaled via `logical_px`. Gap between a keyboard preview and its anchor
/// (item edge, middle, or `avoid` region).
pub(super) const KEYBOARD_GAP_PIXELS: f32 = 10.0;

/// UNIT: logical pixels, scaled via `logical_px`. Minimum room beside an item (or past a row's
/// `Avoid` region) for keyboard placement to sit beside it; below it the item is anchored at its
/// middle instead (`compute_keyboard_layout`).
pub(super) const MIN_BESIDE_ROOM_PIXELS: f32 = 64.0;

/// Keyboard counterpart of `HoverPlacement`: the focused item instead of a cursor, plus whether
/// its text is drawn as a row. Built when the preview opens and again with the size a text
/// preview measured itself at (`text_preview_layout`), the only field that changes.
/// XREF: `src/ui/preview_window/load_dispatch.rs::HoverPlacement`.
#[derive(Clone, Copy)]
pub(super) struct KeyboardPlacement {
    /// Item box on screen `(left, top, right, bottom)`. A box item's preview anchors to these
    /// edges; a row's anchors to `avoid.right` or its middle (`compute_keyboard_layout`).
    pub(super) item_rect: (i32, i32, i32, i32),
    /// Region the `Avoid` setting keeps clear, from
    /// `src/shell/explorer_hook/views.rs::HoveredItem::keyboard_avoid_box`: `Filename` and `Off` ->
    /// drawn name box, `FilenameColumn` -> name column, `Details` -> all text pieces; falls back to
    /// the item box when the view reported no text. Production hovers always send `Some` (`Off` is
    /// read as `Filename`); `None` (tests only) leaves placement to the position mode.
    ///
    /// Always used as item text (`AvoidRegion::text`), never as a column: a row is anchored past
    /// `avoid.right` when it has a tail, so `avoiding_text` is only a fallback step.
    pub(super) avoid: Option<ScreenRegion>,
    /// `ItemText::columns` (`src/shell/explorer_hook/views.rs::ItemText`): `all.right > name.right`,
    /// i.e. text is drawn right of the name piece. With a box at least 4:1 wide this makes the
    /// item a row (`row_shaped` in `compute_keyboard_layout`).
    pub(super) columns: bool,
    /// Media's own size in pixels; `scale_dimensions` scales it into the chosen room.
    pub(super) orig_dims: (u32, u32),
    /// `true` (`Follow Cursor`): grow away from the item (quadrants); `false` (`Best Position`):
    /// centred beside it.
    pub(super) follow_cursor: bool,
    /// When true, ignore item, `Avoid` and position mode; centre the scaled preview in the whole
    /// work area (`compute_keyboard_layout` bypass branch).
    pub(super) bypass_placement: bool,
    /// Scale mode applied to `orig_dims` (see `PreviewScale`).
    pub(super) preview_scale: PreviewScale,
}

/// Box `(max_width, max_height)` and scale a hover's loader is given.
/// CONTRACT: `bypass_placement` passes `layout.preview_w`/`preview_h` with `FitToScreen` (bypass
/// already sized to the work area and cursor-free half-plane; `FitToScreen` stops
/// `scale_dimensions` re-applying the scale share); `painted` passes the planned box at
/// `preview_scale` (see `HoverFacts::is_painted_page`); an opaque bar
/// (`hover_chrome::is_opaque_bar`, i.e. `ChromeBar`) passes the planned box at `FitToScreen`
/// because the layout already fitted the media below the bar; all other kinds pass
/// `layout.max_width`/`max_height` at `preview_scale`.
pub(super) fn hover_load_target(
    layout: &PreviewLayout,
    preview_scale: PreviewScale,
    painted: bool,
    bypass_placement: bool,
    chrome_bar: HoverChromeBar,
) -> (u32, u32, PreviewScale) {
    if bypass_placement {
        (
            layout.preview_w,
            layout.preview_h,
            PreviewScale::FitToScreen,
        )
    } else if painted {
        (layout.preview_w, layout.preview_h, preview_scale)
    } else if hover_chrome::is_opaque_bar(chrome_bar) {
        // The layout already fitted the media below the bar inside the preview's own box; the
        // loader is given that fitted box and asked to fit the file into it whole rather than
        // re-applying the scale share that sized the box before the bar took its rows.
        (
            layout.preview_w,
            layout.preview_h,
            PreviewScale::FitToScreen,
        )
    } else {
        (layout.max_width, layout.max_height, preview_scale)
    }
}

/// Keyboard-hover placement in screen coordinates around the focused item's box (`bounds` = item
/// display work area; `dpi` scales `KEYBOARD_GAP_PIXELS` and `MIN_BESIDE_ROOM_PIXELS`).
///
/// `bypass_placement` centres the scaled preview in the whole work area, ignoring item, `Avoid`
/// and position mode.
///
/// Otherwise a row is `columns && item_width >= item_height * 4` (`row_shaped`; `columns` is
/// `HoveredItem::draws_columns`, built from `ItemText` by a batched child walk in
/// `src/shell/explorer_hook/ui_elements.rs::item_text_box`). A row whose `avoid.right` is past
/// `item_left` and at most `bounds.right - gap - min_beside_room` places its preview just past
/// `avoid.right` on the row's line: `Best Position` centres vertically on the row; `Follow Cursor`
/// uses the larger of the room below/above the item rect and anchors on that side. A row without
/// such a tail and every box item use box/middle anchors: `Follow Cursor` picks the quadrant (BR,
/// BL, TR, TL, first on a tie) with the largest `scale_in_room`; `Best Position` picks the side of
/// the anchor (left only if strictly larger and positive) and centres on the anchor's line.
///
/// `avoid` reaches `avoiding_text` as item text (`AvoidRegion::text`), never as a column, with
/// `cursor: None`. Production keyboard hovers always carry `Some` (`KeyboardPlacement::avoid`).
pub(super) fn compute_keyboard_layout(
    placement: KeyboardPlacement,
    bounds: ScreenBounds,
    dpi: u32,
) -> Option<PreviewLayout> {
    let KeyboardPlacement {
        item_rect,
        avoid,
        columns,
        orig_dims,
        follow_cursor,
        bypass_placement,
        preview_scale,
    } = placement;

    if bypass_placement {
        let work_w = bounds.width();
        let work_h = bounds.height();
        if orig_dims.0 == 0 || orig_dims.1 == 0 || work_w <= 0 || work_h <= 0 {
            return None;
        }
        let max_width = work_w as u32;
        let max_height = work_h as u32;
        let (preview_w, preview_h) = scale_dimensions(
            orig_dims.0,
            orig_dims.1,
            max_width,
            max_height,
            preview_scale,
        );
        if preview_w == 0 || preview_h == 0 {
            return None;
        }
        let pos_x = centered_left((bounds.left + bounds.right) / 2, preview_w as i32, bounds);
        let pos_y = centered_top((bounds.top + bounds.bottom) / 2, preview_h as i32, bounds);
        return Some(PreviewLayout {
            pos_x,
            pos_y,
            max_width,
            max_height,
            preview_w,
            preview_h,
        });
    }

    let (item_left, item_top, item_right, item_bottom) = item_rect;
    let gap = logical_px(dpi, KEYBOARD_GAP_PIXELS);
    let min_beside_room = logical_px(dpi, MIN_BESIDE_ROOM_PIXELS);
    let (orig_w, orig_h) = (orig_dims.0 as i32, orig_dims.1 as i32);

    // A row of the view: text drawn as columns (`ItemText::columns`, name plus `Details`/`Content`
    // columns) and a box at least 4:1 wide. Its box spans the view, not the display.
    let item_width = (item_right - item_left).max(0);
    let item_height = (item_bottom - item_top).max(1);
    let row_shaped = columns && item_width >= item_height * 4;

    // The room a row offers is the empty tail past its `Avoid` region, not the space past its box
    // edge (a sliver at the view/window edge). Place just past `avoid.right`, on the row's line:
    // width from the tail to `bounds.right - gap`; `Best Position` height = full work area, centred
    // on the row; `Follow Cursor` height = larger of below/above room, anchored on that side of the
    // item rect. At `Avoid Details` this is past all columns; at `Avoid Filename` only past the
    // drawn name (columns after it may be covered).
    //
    // A row without a tail (narrow view, long name) or without an `Avoid` region falls through to
    // middle anchoring. The trailing `avoiding_text` is a no-op there (`pos_x >= avoid.right`).
    if row_shaped {
        if let Some(tail_right) = avoid
            .map(|(_, _, right, _)| right)
            .filter(|right| *right > item_left && bounds.right - *right - gap >= min_beside_room)
        {
            let max_width = (bounds.right - tail_right - gap).max(1) as u32;
            let room_below = bounds.bottom - item_bottom - gap;
            let room_above = item_top - bounds.top - gap;
            // Follow Cursor: room on the larger side (below on ties) so the preview grows away
            // from the row; Best Position: full work-area height, centred on the row like a mouse
            // hover on the cursor line.
            let max_height = if follow_cursor {
                room_below.max(room_above).max(1) as u32
            } else {
                bounds.height().max(1) as u32
            };

            let (preview_w, preview_h) = scale_dimensions(
                orig_dims.0,
                orig_dims.1,
                max_width,
                max_height,
                preview_scale,
            );
            if preview_w == 0 || preview_h == 0 {
                return None;
            }

            let pos_x = tail_right + gap;
            let pos_y = if !follow_cursor {
                centered_top((item_top + item_bottom) / 2, preview_h as i32, bounds)
            } else if room_below >= room_above {
                item_bottom + gap
            } else {
                item_top - gap - preview_h as i32
            };

            let layout = PreviewLayout {
                pos_x,
                pos_y,
                max_width,
                max_height,
                preview_w,
                preview_h,
            };

            return Some(avoiding_text(
                layout,
                orig_dims,
                preview_scale,
                Clearance {
                    text: avoid.map(AvoidRegion::text),
                    gap,
                    cursor: None,
                },
                bounds,
                dpi,
            ));
        }
    }

    // Anchor: the item's own edges for a box; its middle for a row with no tail (mirrors the
    // mouse path anchoring on the cursor; the preview may cover the row).
    let (anchor_left, anchor_top, anchor_right, anchor_bottom) = if row_shaped {
        let center_x = (item_left + item_right) / 2;
        let center_y = (item_top + item_bottom) / 2;
        (center_x, center_y, center_x, center_y)
    } else {
        (item_left, item_top, item_right, item_bottom)
    };

    if follow_cursor {
        // Quadrant-based positioning relative to what the item is anchored at
        let quadrants = [
            // Bottom-Right of it
            (
                bounds.right - anchor_right - gap,
                bounds.bottom - anchor_bottom - gap,
                anchor_right + gap,
                anchor_bottom + gap,
            ),
            // Bottom-Left of it
            (
                anchor_left - bounds.left - gap,
                bounds.bottom - anchor_bottom - gap,
                bounds.left,
                anchor_bottom + gap,
            ),
            // Top-Right of it
            (
                bounds.right - anchor_right - gap,
                anchor_top - bounds.top - gap,
                anchor_right + gap,
                bounds.top,
            ),
            // Top-Left of it
            (
                anchor_left - bounds.left - gap,
                anchor_top - bounds.top - gap,
                bounds.left,
                bounds.top,
            ),
        ];

        let mut best_quadrant = 0;
        let mut best_scale: f32 = 0.0;

        for (i, &(avail_w, avail_h, _, _)) in quadrants.iter().enumerate() {
            if avail_w <= 0 || avail_h <= 0 {
                continue;
            }
            let scale = scale_in_room(
                avail_w as f32,
                avail_h as f32,
                orig_w as f32,
                orig_h as f32,
                preview_scale,
            );
            if scale > best_scale {
                best_scale = scale;
                best_quadrant = i;
            }
        }

        if best_scale <= 0.0 {
            return None;
        }

        let (avail_w, avail_h, _, _) = quadrants[best_quadrant];
        let max_width = avail_w.max(1) as u32;
        let max_height = avail_h.max(1) as u32;

        let (preview_w, preview_h) = scale_dimensions(
            orig_dims.0,
            orig_dims.1,
            max_width,
            max_height,
            preview_scale,
        );
        let media_width = preview_w as i32;
        let media_height = preview_h as i32;

        if media_width <= 0 || media_height <= 0 {
            return None;
        }

        let (pos_x, pos_y) = match best_quadrant {
            0 => (anchor_right + gap, anchor_bottom + gap),
            1 => (anchor_left - gap - media_width, anchor_bottom + gap),
            2 => (anchor_right + gap, anchor_top - gap - media_height),
            3 => (
                anchor_left - gap - media_width,
                anchor_top - gap - media_height,
            ),
            _ => (anchor_right + gap, anchor_bottom + gap),
        };

        let layout = PreviewLayout {
            pos_x,
            pos_y,
            max_width,
            max_height,
            preview_w,
            preview_h,
        };

        Some(avoiding_text(
            layout,
            orig_dims,
            preview_scale,
            Clearance {
                text: avoid.map(AvoidRegion::text),
                gap,
                cursor: None,
            },
            bounds,
            dpi,
        ))
    } else {
        // Best Position: pick the left or right side of the anchor (item edges for a box, middle
        // for a tailless row) with the larger `scale_in_room`. If neither side has
        // `min_beside_room`, place from the anchor's middle with the work area's own room instead
        // (a sliver past an edge is worse); a tailless row is already anchored there.
        let edge_left_width = anchor_left - bounds.left - gap;
        let edge_right_width = bounds.right - anchor_right - gap;

        let (left_anchor_x, right_anchor_x, left_width, right_width) =
            if edge_left_width < min_beside_room && edge_right_width < min_beside_room {
                let center = ((anchor_left + anchor_right) / 2).clamp(bounds.left, bounds.right);
                (
                    center,
                    center,
                    center - bounds.left - gap,
                    bounds.right - center - gap,
                )
            } else {
                (anchor_left, anchor_right, edge_left_width, edge_right_width)
            };

        let full_height = bounds.height();

        let left_scale = scale_in_room(
            left_width as f32,
            full_height as f32,
            orig_w as f32,
            orig_h as f32,
            preview_scale,
        );
        let right_scale = scale_in_room(
            right_width as f32,
            full_height as f32,
            orig_w as f32,
            orig_h as f32,
            preview_scale,
        );

        let (use_left, max_width, max_height) = if left_scale > right_scale && left_width > 0 {
            (true, left_width.max(1) as u32, full_height as u32)
        } else if right_width > 0 {
            (false, right_width.max(1) as u32, full_height as u32)
        } else {
            return None;
        };

        let (preview_w, preview_h) = scale_dimensions(
            orig_dims.0,
            orig_dims.1,
            max_width,
            max_height,
            preview_scale,
        );
        let media_width = preview_w as i32;
        let media_height = preview_h as i32;

        if media_width <= 0 || media_height <= 0 {
            return None;
        }

        let pos_x = if use_left {
            left_anchor_x - gap - media_width
        } else {
            right_anchor_x + gap
        };
        // Same rule as the mouse path: centered on the line the preview belongs to.
        let pos_y = centered_top((anchor_top + anchor_bottom) / 2, media_height, bounds);

        let layout = PreviewLayout {
            pos_x,
            pos_y,
            max_width,
            max_height,
            preview_w,
            preview_h,
        };

        Some(avoiding_text(
            layout,
            orig_dims,
            preview_scale,
            Clearance {
                text: avoid.map(AvoidRegion::text),
                gap,
                cursor: None,
            },
            bounds,
            dpi,
        ))
    }
}

/// Keep a pinned window's box on a display: clamp so at least
/// `logical_px(dpi, PIN_KEEP_ON_SCREEN_PIXELS).max(8)` physical pixels of the box (capped at its own
/// width/height, so a smaller box stays wholly inside) remain within the work area.
///
/// The display is the one `displays::display_at` resolves from the box's own middle
/// (`Displays::nearest`, `MONITOR_DEFAULTTONEAREST` semantics), not its left edge or caption. It
/// arrives as `&dyn Displays` so tests drive it through `RecordedDisplays` without attaching a
/// monitor (`src/ui/preview_window/displays.rs`; `RecordedDisplays::points_asked_about`).
///
/// Top edge: this wrapper passes `allow_past_top = true`, so the box may sit above the work area
/// as long as `vertical_keep` of its bottom stays on screen; `clamp_pinned_box_within_top` pins
/// the top instead. The window keeps its size: only its position is clamped.
pub(super) fn clamp_pinned_box(
    box_: ScreenRegion,
    dpi: u32,
    displays: &dyn Displays,
) -> ScreenRegion {
    clamp_pinned_box_by(box_, dpi, displays, true)
}

/// Same clamp as `clamp_pinned_box`, but the top edge is pinned to the work-area top
/// (`allow_past_top = false`) instead of allowing `vertical_keep` of the box above it. Callers:
/// pin take-up (`src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts`), swap
/// content (`src/ui/preview_window/pin_swap.rs::pin_swap_content`), and zoom when the box has not
/// already been carried past the top (`src/ui/preview_window/pin_zoom.rs::pin_zoom_to`).
pub(super) fn clamp_pinned_box_within_top(
    box_: ScreenRegion,
    dpi: u32,
    displays: &dyn Displays,
) -> ScreenRegion {
    clamp_pinned_box_by(box_, dpi, displays, false)
}

/// Shared body of `clamp_pinned_box`/`clamp_pinned_box_within_top`; `allow_past_top` chooses the
/// top rule: `true` keeps `vertical_keep` of the bottom on screen, `false` clamps `top >= anchor.top`.
fn clamp_pinned_box_by(
    box_: ScreenRegion,
    dpi: u32,
    displays: &dyn Displays,
    allow_past_top: bool,
) -> ScreenRegion {
    // UNIT: physical pixels; `min(width/height)` makes a box smaller than `keep` stay wholly inside.
    let keep = logical_px(dpi, PIN_KEEP_ON_SCREEN_PIXELS).max(8);
    let width = (box_.2 - box_.0).max(1);
    let height = (box_.3 - box_.1).max(1);

    let anchor = displays::display_at(displays, box_.0 + width / 2, box_.1 + height / 2).work_area;
    let horizontal_keep = keep.min(width);
    let vertical_keep = keep.min(height);

    let mut left = box_.0;
    let mut top = box_.1;

    if left + horizontal_keep > anchor.right {
        left = anchor.right - horizontal_keep;
    }
    if left < anchor.left - width + horizontal_keep {
        left = anchor.left - width + horizontal_keep;
    }
    if top + vertical_keep > anchor.bottom {
        top = anchor.bottom - vertical_keep;
    }
    if allow_past_top {
        if top < anchor.top - height + vertical_keep {
            top = anchor.top - height + vertical_keep;
        }
    } else if top < anchor.top {
        top = anchor.top;
    }

    (left, top, left + width, top + height)
}
