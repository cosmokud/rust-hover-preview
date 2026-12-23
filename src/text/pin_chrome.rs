//! The chrome a pinned preview wears: the caption above its media, and the round bubble it
//! collapses into.
//!
//! Both are painted into a surface of their own and copied onto the frame's, which is what
//! keeps the drawing of them out of the file that holds the preview window and its media: a
//! caption is a bar, a title and a row of glyphs, and a bubble is a circle — none of it knows
//! what a file is.
//!
//! The colors are the text preview's own theme rather than a palette of this app's (see
//! [`ChromePalette`]): a preview is a page of text, a picture, a card or a video, and the
//! chrome around one belongs to the same app whichever it turned out to be.
//!
//! Everything written here is written *premultiplied* — the color a pixel carries is its own
//! color times its coverage — which is the form the layered surface is in and the form
//! `UpdateLayeredWindow` with `AC_SRC_ALPHA` reads (see `compose_preview_row`). The one
//! exception is GDI, which knows nothing of an alpha channel: what it draws leaves the alpha
//! byte at zero, so a caption is closed by handing every pixel its coverage back.
//!
//! The chrome lives in nine files below: `transport` for the bar a playing file is driven and
//! drawn from, `caption` for the strip above it, `bubble` for the two panels that float over
//! the media rather than standing in it, `menu` for the panel a card's right-click opens,
//! `find_bar` for the card a page's find bar floats in, `playlist` for the band a pinned sound's
//! card grows under it, `page_marks` for the two marks a page of
//! text wears — the caret over its text and the **Read only** pill on its caption — `lucide` for
//! the Lucide icons on the caption's buttons, and `primitives` for the palette and the shapes,
//! marks and text runs the other eight are drawn from. What is left in this file is the way in:
//! every name the rest of the tree reaches as `pin_chrome::`, and the imports the tests beside it
//! read the five through.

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
