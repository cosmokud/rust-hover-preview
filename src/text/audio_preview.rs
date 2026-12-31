//! Audio previews: the sound-file card — mark, file name, facts line, clock/seek bar, and pin
//! controls — laid out and painted by `src/text/audio_preview/card.rs` and
//! `src/text/audio_preview/page.rs`.
//!
//! Painted with the shared GDI/theme layer (`src/text/text_paint.rs`, `src/text/text_theme.rs`)
//! like the text and archive previews; not text-only: `src/text/audio_preview/page.rs::paint`
//! draws the mark (disc/ring helpers from `src/text/pin_chrome.rs`), hairline rule, seek bar, and
//! optional control glyphs.
//!
//! `measure`/`render` (`src/text/audio_preview/card.rs`) both call
//! `src/text/audio_preview/page.rs::build_page` and keep no `Page`. Content width fills
//! `box_width - 2*padding`, floored at `body_advance * MIN_CONTENT_ADVANCES`, so total width is
//! `max(box_width, floor + 2*padding)`; height is the fixed content-driven strip
//! (`bar_row.top + bar_row.height + padding`), with `box_height` only the too-short guard
//! (`src/text/audio_preview/page.rs::empty_page`, height 1). What is cached is the probe answer in
//! `src/readers/audio_track.rs::{probed, ask}` (run memo `PROBED` read by `probed`; `ask` falls
//! back to the disk memo keyed by path/mtime/len), so clock repaints and repeat hovers lay out a
//! cached `Track` without probing.
//!
//! Dynamic fields, all driven by the preview loop through
//! `src/ui/preview_window/media_data.rs::MediaData::refresh_audio_card` (and `relayout_audio_card`
//! on resize): `Card::{elapsed, duration}` (clock + bar), `name_offset`/`facts_offset` from
//! `NameScroll` (sideways marquee for an overflowing name or facts line; a pin's facts line is
//! engaged only while a pointer rests on its `facts_rect` row, while a hover's stays engaged),
//! `Card::beat` (mark pulse from `src/ui/preview_window/audio_meter.rs::output_beat`), and the
//! pin-only `CardChrome` (`playing`, `volume`, `always_on_top`, `detached`, `hovered`/`pressed`,
//! `window_buttons`). A painted preview is otherwise drawn once and held.
//!
//! Controls exist only on a pinned card (`Card::controls: Some`); a hover card passes `None` (its
//! window is nobody's and a click lands on the file behind it), so it has no buttons and its bar
//! spans margin to margin. `CardControl` has nine hit targets (`CARD_CONTROL_BOXES`): four window
//! buttons in the top corner (`AlwaysOnTop`, `Detach`, `Minimize`, `Close`) plus the bar row's
//! `Previous`/`Play`/`Next` at left, `Seek` bar between, `Volume` at right. Window buttons stand
//! in the name line's own rows at twice the top-margin side and show only while the pointer is in
//! `window_button_band` (vertical) and `window_button_span` (columns); they cost no height and a
//! long name scrolls underneath them with box/scroll unchanged. Transport buttons are centered on
//! `bar_row`, costing bar width rather than height. Hit tests and boxes are rebuilt from the page
//! layout arithmetic in `src/text/audio_preview/card.rs::{control_at, control_box,
//! control_hit_boxes, bar_share_at}` — never cached coordinates — so draw and hit-test cannot
//! disagree. Window-button hit boxes answer whenever the card has controls, even while hidden
//! (`src/text/audio_preview/card.rs::control_at`).
//!
//! This file (`src/text/audio_preview.rs`) is the `crate::text::audio_preview::*` re-export surface
//! plus the `#[cfg(test)]` imports shared with `src/text/audio_preview/tests.rs`.

mod card;
mod page;

/// Test-only re-export of `card::NAME_HOLD` (`src/text/audio_preview/card.rs::NAME_HOLD`), the
/// hold a scroll keeps at the start and either end; tests wait it out (app code reads it inside
/// `card`).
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
