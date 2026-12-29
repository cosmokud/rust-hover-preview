//! The card a sound file is previewed as.
//!
//! A sound has no picture, so what a hover shows is what a person wants to know about one: a
//! mark, the file's name, what the file holds, and how far into it the sound is while it
//! plays. It is painted with the same GDI layer a text preview uses and colored by the same
//! theme, which is what keeps the three painted previews looking like one app — and it is
//! made of text and rules and nothing else, because that is what the layer draws.
//!
//! Two calls share the work, as they do for text and for an archive: `measure` answers how big
//! the card wants to be before the window is placed, and `render` fills the box the layout
//! settled on. Both build the same page and neither keeps it — what is cached is the track the
//! card is drawn from (`audio_track`), so a repaint of the clock is a layout rather than a
//! probe, and a second hover of the file is a layout rather than a probe as well.
//!
//! Two things change while the card is on screen, and both are the preview loop's: the clock,
//! with the bar under it, which is drawn from a player that is running, and the two lines that are
//! scrolled across the card sideways rather than being cut short where the card has no room for
//! them — the name under the mark, and the facts line over the bar (see [`NameScroll`],
//! `Card::name_offset` and `Card::facts_offset`). A painted preview of this app's is otherwise
//! drawn once and held, so the preview loop is what asks for the card again while a sound is
//! playing (see `MediaData::refresh_audio_card`).
//!
//! The card carries its own controls when it is the card a pinned window is showing: the three
//! buttons at the left of its bar row, the bar itself, the volume button at the bar's right, and
//! the pin's own two window buttons — the minimize that shrinks the pin into its bubble and the
//! close that ends it — stood in the top corner, in the name line's own rows, at twice the side
//! the card's own top margin would hold (see `window_button_boxes`).
//! Every question about where one of them is is answered against the card's own layout (see
//! [`control_at`], [`control_box`] and [`bar_share_at`]) rather than against anything kept beside
//! it, because a button laid out by one arithmetic and hit-tested by another answers a press in
//! the middle of the facts line. Only a pinned window asks: a hover's own window is a window
//! nobody is in, and a click on one of those lands on the file behind it, so the card a hover
//! shows is the card it has always been — no buttons, and a bar from margin to margin (see
//! [`Card::controls`]). The row the buttons stand in is the bar's own line either way, so what
//! those buttons cost is the width of the bar, not the height of the card (see `bar_row`). The
//! two window buttons cost no height either: they stand in the name's own rows, which is room the
//! card has already, and they come and go with the hand — a hand near the buttons themselves, in
//! their own band and across their own columns, is what asks for them (see `window_button_band`
//! and `window_button_span`) — so a pin's card is still the size a hover's is, and a name too long
//! for the card runs underneath the buttons while they are up, its box and its scroll unchanged.
//!
//! The card a sound is previewed as lives in two files below: `card` for what the card says and
//! the two calls that draw it, and `page` for the page it is laid out and painted from. What is
//! left in this file is the way in — every name the rest of the tree reaches as `audio_preview::`
//! — and the imports the tests beside it read the card and its page through.

mod card;
mod page;

/// The hold a scroll keeps at either end, read by the tests that wait one out rather than by anything
/// the app runs (see `card::NAME_HOLD`).
#[cfg(test)]
pub(crate) use card::NAME_HOLD;
pub(crate) use card::{
    bar_share_at, clock, control_at, control_box, control_hit_boxes, extension_of, facts_of,
    facts_rect, facts_scroll, measure, name_of, render, size_label, AudioPreviewOptions, Card,
    CardChrome, CardControl, Fact, FactKind, NameScroll, CARD_CONTROL_BOXES,
};
pub(crate) use page::{window_button_band, window_button_span};

#[cfg(test)]
use crate::config::config::TextTheme;
#[cfg(test)]
use crate::readers::audio_track::Track;
#[cfg(test)]
use crate::text::text_paint::{blend, readable, rgb, scaled, TextMetrics, BODY_LEVEL};
#[cfg(test)]
use crate::text::text_theme;
#[cfg(test)]
use card::{
    bitrate_label, channel_label, rate_label, BAR_GAP_PIXELS, BAR_PIXELS, BAR_REACH_PIXELS,
    CONTROL_GAP_PIXELS, CONTROL_SIDE_PIXELS, HEADER_LEVEL, MIN_CONTENT_ADVANCES, TIME_GAP_ADVANCES,
    WINDOW_BUTTON_GAP_PIXELS,
};
#[cfg(test)]
use page::{
    bar_band, bar_row, build_page, clock_runs, facts_edge, facts_right, facts_width, fill_span,
    text_width, CardBoxes, Page,
};
#[cfg(test)]
use std::path::Path;
#[cfg(test)]
use std::time::{Duration, Instant};
#[cfg(test)]
use windows::Win32::Foundation::RECT;
#[cfg(test)]
use windows::Win32::Graphics::Gdi::{CreateCompatibleDC, DeleteDC};

#[cfg(test)]
mod tests;
