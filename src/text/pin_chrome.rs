//! Hand-drawn chrome shared by pinned previews and hover previews: caption strips, transport bars,
//! collapse bubble and tooltips, right-click menu, find-bar card, playlist band, info panel, text
//! caret/read-only pill, Lucide caption icons, and the primitives they all paint from.
//!
//! UNIT: painted pixels are BGRA. Layered/shadow surfaces write premultiplied alpha
//! (`primitives::put`), the form `UpdateLayeredWindow` with `AC_SRC_ALPHA` composites
//! (`src/ui/preview_window/pixels.rs::compose_preview_row`). GOTCHA: GDI writes colour but no
//! alpha byte; every GDI-painted strip seals alpha to 255 after drawing (caption, info_panel,
//! find_bar, transport), and `caption::paint_hover_chrome` remultiplies all four channels by
//! `opacity / 255`.
//!
//! Submodules: `transport` (pinned transport strips, volume/FPS popups, card control glyphs),
//! `caption` (pinned caption, hover chrome bar, single-line info panel, button glyphs/text layout),
//! `bubble` (tooltip panel, collapse bubble, failure mark), `menu` (right-click popup),
//! `find_bar` (find card over a pinned page), `info_panel` (columns info panel layout/paint,
//! single-line text lines, selection wash), `playlist` (band under a pinned sound's card),
//! `page_marks` (caret and
//! Read-only pill), `lucide` (Lucide path icons), `primitives` (palette, pixel ops, shapes, text
//! measuring, DpiScale).
//!
//! The `pub(crate) use` re-exports below are the crate-facing `pin_chrome::` surface; the
//! `#[cfg(test)]` imports feed `tests.rs` and
//! `src/text/pin_chrome/tests/{bubble,caption,find_bar,menu,playlist,transport}.rs`.

mod bubble;
mod caption;
mod find_bar;
mod info_panel;
mod lucide;
mod menu;
mod page_marks;
mod playlist;
mod primitives;
mod transport;

pub(crate) use bubble::{
    average_color, paint_bubble, paint_failure_mark, paint_tooltip, peak_bars, tooltip_gap,
    tooltip_layout, tooltip_panel_size, tooltip_shadow, BubbleArt, BubbleMark, TooltipText,
    BUBBLE_BARS,
};
pub(crate) use caption::{
    button_at, button_boxes, button_strip, caption_fits, caption_text_layout, caption_tooltip_text,
    hover_bar_natural_width, measure_caption_text, paint_caption, paint_hover_chrome,
    paint_hover_info_panel, release_caption_surface, Caption, CaptionButton, CaptionTextLayout,
    CaptionTextPart,
};
pub(crate) use find_bar::{
    count_text as find_bar_count_text, find_bar_layout, find_bar_surface_size, paint_find_bar,
    query_index_at, FindBar, FindBarPaint, FindBarPart,
};
pub(crate) use info_panel::{
    info_panel_layout, info_panel_text_lines, paint_info_panel, paint_info_panel_selection,
    single_line_info_panel_text_lines, InfoPanelLayout, InfoPanelTextLine,
};
pub(crate) use menu::{
    menu_flyout_from_menu, menu_flyout_gap_holds, menu_popup_from_point, menu_popup_shifted,
    menu_row_at, paint_menu_popup, paint_menu_popup_at, MenuArrow, MenuMark, MenuPopup, MenuRow,
    MENU_SHADOW_PIXELS,
};
pub(crate) use page_marks::{clear_read_only_pill_widths, paint_text_caret};
pub(crate) use playlist::{
    name_travel, paint_playlist, playlist_edge_at, playlist_layout, playlist_reach, playlist_row,
    playlist_row_at, playlist_row_height, playlist_scroll_at, playlist_scroll_max, playlist_shown,
    playlist_step_pick, playlist_thumb_grab, playlist_track_holds, search_close_holds,
    search_field_holds, search_field_top, search_index_at, snapped_playlist_height, PlaylistBand,
    PlaylistEdge, PlaylistLayout, PlaylistRow, PlaylistSearch, WHEEL_ROWS as PLAYLIST_WHEEL_ROWS,
};
pub(crate) use primitives::{
    fill_disc, fill_ring, release_scratch_measure_surface, stroke_segment, surface_pixels,
    ChromePalette,
};
#[allow(unused_imports)]
pub(crate) use primitives::{DpiScale, GdiTextMeasurer, TextMeasurer};
pub(crate) use transport::{
    clear_clock_widths, clock_width, fps_at, fps_popup_from_button, paint_card_control,
    paint_fps_popup, paint_fps_popup_text, paint_transport, paint_volume_popup, transport_part_at,
    transport_share_at, volume_popup_bounds, volume_popup_from_button, volume_share_at, BarShape,
    ControlGlyph, TransportPart, TransportState, VolumePopup,
};

#[cfg(test)]
use crate::config::config::DEFAULT_ANIMATED_FPS_MAX;
#[cfg(test)]
use crate::text::text_paint::{self, DibSurface};
#[cfg(test)]
use caption::{fit_title, longest_prefix_that_fits, paint_glyph, CaptionButtonBox, BUTTON_PIXELS};
#[cfg(test)]
use find_bar::{
    index_at_column, query_origin, query_run, step_mark_legs, step_mark_shape,
    FIND_BAR_CARET_MARGIN, FIND_BAR_COUNT_WIDTH, FIND_BAR_MARGIN, FIND_BAR_SCROLLBAR_GAP,
};
#[cfg(test)]
use primitives::{
    caption_style, clock_text, draw_chevron, measure_run, measure_text, GLYPH_PIXELS,
};
#[cfg(test)]
pub(crate) use transport::volume_popup_layout;
#[cfg(test)]
use transport::{
    draw_pause_glyph, draw_play_glyph, draw_track_step, fps_popup_text_rect, fps_thumb_row,
    size_in, strip_gap, volume_thumb_row, FPS_PANEL_TEXT_GAP, VOLUME_COLLAR_PIXELS,
    VOLUME_PANEL_GAP, VOLUME_PANEL_WIDTH, VOLUME_THUMB_RADIUS,
};
#[cfg(test)]
use windows::Win32::Foundation::RECT;

#[cfg(test)]
mod tests;
