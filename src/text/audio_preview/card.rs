//! Sound preview card: caller options, track facts, heading/scroll state, `measure`/`render`, and
//! the position queries callers outside the page ask (`bar_share_at`, `control_at`, `control_box`,
//! `control_hit_boxes`, `facts_rect`, `facts_scroll`).
//!
//! XREF: `src/text/audio_preview/page.rs` owns `build_page`, row metrics and `CardBoxes` layout.
//! Position queries rebuild those boxes from the page's own arithmetic instead of caching
//! coordinates, so hit-testing and painting cannot drift apart.

use super::page::{
    bar_band, bar_row, build_page, control_boxes, facts_edge, facts_right, facts_row, facts_width,
    holds, name_style, paint, text_width,
};
use crate::config::config::TextTheme;
use crate::readers::audio_track::Track;
use crate::text::text_paint::{DibSurface, TextMetrics, BODY_LEVEL};
use crate::text::text_theme;
use std::path::Path;
use std::time::{Duration, Instant};
use windows::Win32::Foundation::RECT;
use windows::Win32::Graphics::Gdi::{CreateCompatibleDC, DeleteDC};

/// Mark cell width in header advances (`build_page` shifts the name right by this much).
/// UNIT: header advances. The dot is drawn (not a glyph) at 0.2 * `Mark::reach`
/// (`src/text/audio_preview/page.rs::MARK_DOT_SHARE`); see `src/text/audio_preview/page.rs::mark`.
pub(crate) const MARK_CELL_ADVANCES: i32 = 2;

/// Gap between the facts line and the clock readout at the right edge.
/// UNIT: body advances; used by `src/text/audio_preview/page.rs::facts_right` only when a
/// clock exists.
pub(super) const TIME_GAP_ADVANCES: i32 = 3;

/// Content-width floor in body advances: `build_page` clamps `content` to at least
/// `body_advance * MIN_CONTENT_ADVANCES`, so a tiny room still yields a full-width card.
/// WHY: leaves a usable seek bar after the four row buttons are carved out of the bar row
/// (`src/text/audio_preview/page.rs::control_boxes`); row buttons never grow the card height.
pub(super) const MIN_CONTENT_ADVANCES: i32 = 34;

/// Header size level for the name (same level as `src/text/archive_preview.rs::HEADER_LEVEL`).
/// The mark centres on this level's ink band (`src/text/audio_preview/page.rs::mark`).
pub(super) const HEADER_LEVEL: u8 = 3;

/// Hairline under the name (`RULE_PIXELS`) and the gap above and below it (`RULE_GAP_PIXELS`).
/// UNIT: logical pixels, scaled via `metrics.scale`.
pub(super) const RULE_PIXELS: i32 = 1;
pub(super) const RULE_GAP_PIXELS: i32 = 5;

/// Bar height (`BAR_PIXELS`: row height and played-part thickness) and track hairline
/// (`TRACK_PIXELS`), both centred in the bar row. UNIT: logical pixels, scaled by `metrics.scale`.
pub(super) const BAR_PIXELS: i32 = 3;
pub(super) const TRACK_PIXELS: i32 = 1;

/// Gap between the facts line and the bar row; also `bar_band`'s reach above the bar.
/// UNIT: logical pixels, scaled by `metrics.scale`.
pub(super) const BAR_GAP_PIXELS: i32 = 10;

/// Extra press reach below the bar row, added to the band in
/// `src/text/audio_preview/page.rs::bar_band` and clamped to the card bottom (`bar_row +
/// padding`). WHY: the visible bar is 3px; above it the facts gap is already generous, below it
/// the band takes the bottom margin except a small leftover that carries the window.
/// UNIT: logical pixels, scaled by `metrics.scale`.
pub(super) const BAR_REACH_PIXELS: i32 = 8;

/// Row button side (`CONTROL_SIDE_PIXELS`) and gap between adjacent row controls
/// (`CONTROL_GAP_PIXELS`). UNIT: logical pixels scaled by `metrics.scale`. GOTCHA: buttons are
/// wider than the 3px bar and centred on its row, reaching into the rows above/below; card
/// height does not grow (`src/text/audio_preview/page.rs::bar_row`, `control_boxes`).
pub(super) const CONTROL_SIDE_PIXELS: i32 = 16;
pub(super) const CONTROL_GAP_PIXELS: i32 = 2;

/// Gap around the four window buttons in the card's top corner: to the top/right border and
/// between adjacent buttons. Also sets the button side: `side = (padding - 2*gap) * 2` (twice
/// the top margin left after two gaps; `src/text/audio_preview/page.rs::window_button_side`).
/// UNIT: logical pixels.
pub(super) const WINDOW_BUTTON_GAP_PIXELS: i32 = 2;

/// Hit-box extension below a drawn window button: 3 logical px = the 2px gap-sized share
/// (`WINDOW_BUTTON_GAP_PIXELS`) plus 1px of the name line's leading. The hit box also extends up
/// to y=0 (`src/text/audio_preview/page.rs::window_button_boxes`); GOTCHA: it does reach into
/// the name line's rows, so window buttons and name overlap while the buttons are shown.
pub(super) const WINDOW_BUTTON_CUSHION_PIXELS: i32 = 3;

/// Horizontal reveal beyond the leftmost/rightmost window button. UNIT: logical pixels scaled
/// by `metrics.scale`; used by `src/text/audio_preview/page.rs::window_button_span` with the
/// vertical `window_button_band`.
pub(super) const WINDOW_BUTTON_REVEAL_PIXELS: i32 = 16;

/// Undefined-duration chase block: `CHASE_SECONDS` = seconds per crossing cycle; `CHASE_DIVISOR`
/// = divisor of bar width for block width (min 6px physical, clamped to bar width) in
/// `src/text/audio_preview/page.rs::fill_span`.
pub(super) const CHASE_SECONDS: f64 = 2.0;
pub(super) const CHASE_DIVISOR: i32 = 5;

/// Hold at the start and both ends of an engaged scroll. UNIT: time (1 s); also governs the
/// playlist marquee through `NameScroll` (`src/ui/preview_window/pin_playlist.rs`).
pub(crate) const NAME_HOLD: Duration = Duration::from_millis(1000);

/// Milliseconds per font advance for scroll speed. UNIT: ms/advance (~10 advances/s);
/// `NameScroll::advance` converts cadence using it, with the step clamped to >= 1px, so
/// characters/second is scale-invariant.
pub(crate) const NAME_ADVANCE_MS: u128 = 100;

/// Binary megabyte divisor for `size_label` (1024*1024); label still reads `MB`. UNIT: bytes.
const BYTES_IN_A_MEGABYTE: f64 = 1048576.0;

/// Card construction options captured by the caller so every repaint uses the options the frame
/// was measured with. UNIT: `font_scale_percent` is percent on top of DPI; `mark_offset_y` is the
/// config's logical-pixel offset, added raw to the mark centre in
/// `src/text/audio_preview/page.rs::mark`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct AudioPreviewOptions {
    pub(crate) theme: TextTheme,
    pub(crate) font_scale_percent: u32,
    pub(crate) mark_offset_y: f32,
}

/// Ink category for one fact; each variant maps to one ink in
/// `src/text/audio_preview/page.rs::fact_runs` (`Format` -> numbers ink, `Reading` -> foreground
/// ink, `Note` -> muted ink).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum FactKind {
    /// What the file is: `Track::codec`, or the uppercased extension when no codec was probed.
    /// Drawn in the numbers' ink (`src/text/audio_preview/page.rs::fact_runs` -> `number`).
    Format,
    /// Sound readings: sample rate, bitrate. Drawn in the foreground ink.
    Reading,
    /// Channels and file size. Drawn in the muted ink `blend(foreground, page, 0.45)`
    /// (`src/text/text_paint.rs::blend`).
    Note,
}

/// One fact line item: text plus its ink category (`kind`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Fact {
    pub text: String,
    pub kind: FactKind,
}

/// Everything one audio card draws: name, facts, clock, marquee offsets, beat and pin controls.
///
/// `elapsed`/`duration` come from the caller each paint
/// (`src/ui/preview_window/audio_engine.rs::audio_card`): the Windows engine reports its own
/// position (`src/readers/video_player/playback.rs::position`), the FFmpeg path is timed by
/// `src/ui/preview_window/audio_engine.rs::audio_clock`; `elapsed` is `None` when nothing plays
/// (hover load passes `None`), `duration` is `None` when the track reports none.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Card {
    pub name: String,
    pub facts: Vec<Fact>,
    pub duration: Option<f64>,
    pub elapsed: Option<f64>,
    /// Pixels the name has scrolled left (0 = resting), from `NameScroll::offset()`; always 0
    /// for the hover measurement card and the first frame.
    pub name_offset: i32,
    /// Pixels the facts line has scrolled left (0 = resting); same `NameScroll` state as the name,
    /// but travel is measured against the clock-free room (`facts_scroll`).
    pub facts_offset: i32,
    /// Bass beat 0.0..=1.0 driving the mark's ripples (`src/text/audio_preview/page.rs::mark`);
    /// 0.0 = dot only. The loop feeds
    /// `src/ui/preview_window/audio_meter.rs::output_beat` while a sound plays, `beat_fade`
    /// while a stopped mark decays, else 0.0 (`src/ui/preview_window/event_loop.rs`); stays 0.0
    /// when nothing plays (`src/ui/preview_window/pin_playback.rs::a_sound_is_playing`) or
    /// capture is unavailable.
    pub beat: f32,
    /// Pin controls state; `None` for the hover card, which carries no controls (a click on a
    /// hover card belongs to the file behind it; see `control_at`). Also keeps the hover card's bar
    /// spanning margin-to-margin: `build_page` lays out row buttons only when this is `Some`.
    pub controls: Option<CardChrome>,
}

/// Controls a pinned card hit-tests: three buttons at the bar's left (Previous, Play, Next), the
/// bar (Seek), volume at its right, and four window buttons in the top corner.
/// ORDER: `control_at` tests window buttons, Volume, Previous, Play, Next, then Seek's band.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum CardControl {
    /// Walk to `PinCommand::PreviousFile` (the caption's left arrow).
    Previous,
    /// Toggle hold/resume (`src/ui/preview_window/pin_chrome_layout.rs::ask_pin_audio_toggle`).
    Play,
    /// Walk to `PinCommand::NextFile` (the caption's right arrow).
    Next,
    /// Bar press: seek to `duration * share` immediately, no capture/drag
    /// (`src/ui/preview_window/pin_input.rs::pinned_audio_control_press`).
    Seek,
    /// Toggle the pin's volume popup (`src/ui/preview_window/pin_input.rs::toggle_pin_volume`);
    /// app control, not the player's.
    Volume,
    /// Toggle pin always-on-top
    /// (`src/ui/preview_window/pin_lifecycle.rs::toggle_pin_always_on_top_from_the_pin`).
    AlwaysOnTop,
    /// Detach: hand the pin to its own process via
    /// `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`, called directly from
    /// `src/ui/preview_window/pin_input.rs::pinned_audio_control_release` (not a `PinCommand`;
    /// same call as the caption Detach button). Window button because it acts on the pin, not the
    /// sound.
    Detach,
    /// Minimize: `ask_pin(PinCommand::Minimize)`; the collapse bubble is placed on this button's
    /// hit box (`src/ui/preview_window/pin_bubble.rs::pinned_minimize_box`). Window button, not a
    /// row control, because it acts on the pin.
    Minimize,
    /// Close: `ask_pin(PinCommand::Close)` ends pin, player and window together.
    Close,
}

/// Pin-side state for the card's controls: playback, volume, window state and pointer target.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) struct CardChrome {
    /// Playback is running (`src/ui/preview_window/pin_lifecycle.rs::pinned_audio_chrome`);
    /// selects Play vs Pause glyph.
    pub playing: bool,
    /// Pin volume level; drives the speaker glyph and popup slider.
    pub volume: u32,
    /// Pin is kept on top; drawn in the numbers' ink.
    pub always_on_top: bool,
    /// True when the pin is a detached process (`src/app/detach.rs::is_detached`); the detach glyph
    /// wears the numbers' ink while true.
    pub detached: bool,
    pub hovered: Option<CardControl>,
    pub pressed: Option<CardControl>,
    /// Whether the four window buttons are painted; set from
    /// `src/ui/preview_window/pin_lifecycle.rs::pin_audio_window_buttons_at` (top band +
    /// horizontal span).
    pub window_buttons: bool,
}

/// Horizontal marquee state shared by the card name, the facts line (`facts_scroll`) and the
/// playlist row (`src/ui/preview_window/pin_playlist.rs`).
///
/// INVARIANT: `offset` stays in `0..=travel`; `direction` is 1 (outbound) or -1 (home);
/// `moves()` is true iff `travel > 0 && (engaged || offset > 0)`. The page never steps the scroll:
/// the loop calls `advance` and hands `offset()` to `Card::name_offset`/`facts_offset`.
#[derive(Debug, Clone, Copy)]
pub(crate) struct NameScroll {
    /// Current scroll offset in pixels, left of rest (0..=travel).
    offset: i32,
    /// Maximum offset: `(want - room).max(0)`; 0 = fits and never moves.
    pub(super) travel: i32,
    /// One font advance in pixels; the speed unit so characters/second is scale-invariant.
    advance: i32,
    /// 1 = left/outbound, -1 = right/home.
    direction: i32,
    /// Instant before which `advance` is suppressed while engaged (initial hold and end holds).
    hold_until: Instant,
    /// Card name: engaged from creation (`NameScroll::of`). Facts: always true on a hover card;
    /// on a pin card only while the pointer rests on `facts_rect`
    /// (`src/ui/preview_window/pin_lifecycle.rs::audio_facts_line_engaged`). Playlist row:
    /// engaged while the row is one of `set_the_marquee`'s four travelling rows (`hovered`,
    /// `picked`, `showing`, `named`; `src/ui/preview_window/pin_playlist.rs::set_the_marquee`).
    /// Disengaged runs walk home to 0 and rest there.
    engaged: bool,
}

impl NameScroll {
    /// Scroll state for `name` in a card `width` px wide at `dpi`/`options`; `travel = 0` when the
    /// name fits. Missing DC/metrics degrades to a fitted (non-moving) scroll.
    pub(crate) fn of(name: &str, width: u32, dpi: u32, options: AudioPreviewOptions) -> Self {
        let Some((advance, room, scale)) = name_room(width, dpi, options) else {
            return Self::fitted(0, 0, 1);
        };

        // XREF: `src/text/audio_preview/page.rs::text_width` — measure, never count characters:
        // GDI font-linking draws CJK/fallback glyphs wider than the header face's advance, so a
        // counted fit clips at rest instead of scrolling.
        Self::fitted(
            text_width(&name_style(), name, advance, scale),
            room,
            advance,
        )
    }

    /// Fitted scroll for a run `want` px wide in `room` px at font `advance`: `travel =
    /// (want - room).max(0)`; starts engaged with a `NAME_HOLD` delay. Shared by card name, facts
    /// line (`facts_scroll`) and playlist row (`src/ui/preview_window/pin_playlist.rs`).
    pub(crate) fn fitted(want: i32, room: i32, advance: i32) -> Self {
        Self {
            offset: 0,
            travel: (want - room).max(0),
            advance: advance.max(1),
            direction: 1,
            hold_until: Instant::now() + NAME_HOLD,
            engaged: true,
        }
    }

    /// Whether `advance` would move the run: `travel > 0 && (engaged || offset > 0)`.
    /// Used by the preview loop to pick `AUDIO_NAME_REPAINT` (33 ms) over `AUDIO_CARD_REPAINT`
    /// (250 ms) (`src/ui/preview_window/event_loop.rs`) and by the playlist marquee to decide
    /// whether it still repaints.
    pub(crate) fn moves(&self) -> bool {
        self.travel > 0 && (self.engaged || self.offset > 0)
    }

    /// Set engagement. Engaging sets `direction = 1` (outbound, even mid-return); disengaging lets
    /// `advance` walk back to 0 and rest there (`moves()` false once home).
    pub(crate) fn set_engaged(&mut self, engaged: bool) {
        if engaged == self.engaged {
            return;
        }
        self.engaged = engaged;
        if engaged {
            // Re-engaging resets to outbound regardless of where a release left offset/direction.
            self.direction = 1;
        }
    }

    /// Current offset in pixels (0 = resting left edge).
    pub(crate) fn offset(&self) -> i32 {
        self.offset
    }

    /// Advance by one repaint `cadence` after the last: holds `NAME_HOLD` at start and both ends
    /// while engaged; step = `max(1, advance * cadence_ms / NAME_ADVANCE_MS)` px, ping-ponging
    /// `0..=travel`. Disengaged runs ignore holds and walk monotonically home to 0.
    pub(crate) fn advance(&mut self, now: Instant, cadence: Duration) {
        if !self.moves() || (self.engaged && now < self.hold_until) {
            return;
        }

        // Disengaged: reverse and walk straight home with no turn or hold (see `set_engaged`).
        if !self.engaged {
            self.direction = -1;
        }

        // Scale-invariant speed: one font advance per `NAME_ADVANCE_MS`; integer step, clamped to
        // >= 1px so a repaint never loops without moving.
        let step = ((self.advance as u128 * cadence.as_millis()) / NAME_ADVANCE_MS).max(1) as i32;
        let next = self.offset + step * self.direction;

        if next >= self.travel {
            self.offset = self.travel;
            self.direction = -1;
            self.hold_until = now + NAME_HOLD;
        } else if next <= 0 {
            self.offset = 0;
            self.direction = 1;
            self.hold_until = now + NAME_HOLD;
        } else {
            self.offset = next;
        }
    }
}

/// Layout room for the name as `(advance, room, scale)`: header advance, `width - 2*padding -
/// MARK_CELL_ADVANCES*advance`, font scale. Mirrors `build_page`'s content box / mark cell.
/// Only caller: `NameScroll::of`; `None` if no DC or metrics.
fn name_room(width: u32, dpi: u32, options: AudioPreviewOptions) -> Option<(i32, i32, f32)> {
    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }

    let result = TextMetrics::new(dc, dpi, options.font_scale_percent).map(|metrics| {
        let advance = metrics.advance[HEADER_LEVEL as usize].max(1);
        let room = width as i32 - metrics.padding * 2 - advance * MARK_CELL_ADVANCES;

        (advance, room, metrics.scale)
    });
    unsafe {
        let _ = DeleteDC(dc);
    }

    result
}

/// Marquee state for the facts line: `want = facts_width`, `room = facts_edge - left` with
/// `right = facts_right(card, width - padding, advance, scale)`. Uses the page's own arithmetic so
/// at `offset == travel` the last character ends flush with the drawn box; fitted (travel 0) when
/// the line fits. Called at card put-up via
/// `src/ui/preview_window/audio_engine.rs::audio_facts_marquee`.
///
/// GOTCHA: room is computed once at put-up from the card's clock; if the clock readout widens
/// while scrolling (crossing into `h:mm:ss`), the trailing fact can be clipped until the next
/// card.
pub(crate) fn facts_scroll(
    card: &Card,
    width: u32,
    dpi: u32,
    options: AudioPreviewOptions,
) -> NameScroll {
    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return NameScroll::fitted(0, 0, 1);
    }

    let scroll = TextMetrics::new(dc, dpi, options.font_scale_percent)
        .map(|metrics| {
            let advance = metrics.advance[BODY_LEVEL as usize].max(1);
            let scale = metrics.scale;
            let left = metrics.padding;
            let right = facts_edge(
                &card.facts,
                left,
                facts_right(card, width as i32 - metrics.padding, advance, scale),
                advance,
                scale,
            );

            NameScroll::fitted(
                facts_width(&card.facts, advance, scale),
                (right - left).max(0),
                advance,
            )
        })
        .unwrap_or_else(|| NameScroll::fitted(0, 0, 1));

    unsafe {
        let _ = DeleteDC(dc);
    }

    scroll
}

/// Facts-line row in card pixels for engagement hit-testing: `left = padding`, `right =
/// facts_right(card, width - padding, advance, scale)` (the full clock-free room, not
/// `facts_edge`'s whole-fact back-off), `top/bottom` from `facts_row`. Recorded by
/// `src/ui/preview_window/pin_lifecycle.rs::note_audio_facts_rect` (via
/// `audio_engine::audio_facts_rect`) and tested in `pin_audio_facts_at`.
pub(crate) fn facts_rect(
    card: &Card,
    width: u32,
    dpi: u32,
    options: AudioPreviewOptions,
) -> Option<RECT> {
    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }

    let rect = TextMetrics::new(dc, dpi, options.font_scale_percent).map(|metrics| {
        let advance = metrics.advance[BODY_LEVEL as usize].max(1);
        let row = facts_row(&metrics);

        RECT {
            left: metrics.padding,
            top: row.top,
            right: facts_right(card, width as i32 - metrics.padding, advance, metrics.scale),
            bottom: row.top + row.height,
        }
    });

    unsafe {
        let _ = DeleteDC(dc);
    }

    rect
}

/// Lay out `card` in the room `max_width` x `max_height`; returns `(width, height)`.
/// CONTRACT: width = content box clamped up to `MIN_CONTENT_ADVANCES * body_advance` + padding (so
/// a tiny room can return width > `max_width`); height is content-driven (`bar bottom + padding`).
/// `max_height` is only a guard: shorter than `padding*2 + header line` returns `build_page`'s
/// empty 1px-high page. `None` if the theme or GDI metrics are unavailable.
pub(crate) fn measure(
    card: &Card,
    max_width: u32,
    max_height: u32,
    dpi: u32,
    options: AudioPreviewOptions,
) -> Option<(u32, u32)> {
    let theme = text_theme::loaded(options.theme)?;

    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }
    let result = TextMetrics::new(dc, dpi, options.font_scale_percent)
        .map(|metrics| {
            build_page(
                card,
                theme,
                &metrics,
                max_width,
                max_height,
                options.mark_offset_y,
            )
        })
        .map(|page| (page.width, page.height));
    unsafe {
        let _ = DeleteDC(dc);
    }

    result
}

/// Paint `card` into a `width` x `height` surface; returns opaque BGRA
/// `(pixels, width, height)` (`DibSurface::pixels` forces alpha 255). `None` if theme, surface or
/// metrics are unavailable.
pub(crate) fn render(
    card: &Card,
    width: u32,
    height: u32,
    dpi: u32,
    options: AudioPreviewOptions,
) -> Option<(Vec<u8>, u32, u32)> {
    let theme = text_theme::loaded(options.theme)?;

    let surface = DibSurface::create(width, height)?;
    let metrics = TextMetrics::new(surface.dc, dpi, options.font_scale_percent)?;
    let page = build_page(card, theme, &metrics, width, height, options.mark_offset_y);
    paint(&surface, &page, theme, metrics.scale);

    Some((surface.pixels(), surface.width, surface.height))
}

/// Fraction `0.0..=1.0` along the card's bar for a point, or `None` outside the press band or when
/// the bar has no width.
///
/// Hit band is `src/text/audio_preview/page.rs::bar_band`: bar row (`BAR_PIXELS` high) +
/// `BAR_GAP_PIXELS` above + `BAR_REACH_PIXELS` below, clamped to the card bottom (`bar_row +
/// padding`); `control_at` uses the same band so both agree. CONTRACT: `controls` selects the
/// layout — `true` measures across `CardBoxes::bar` between the row buttons, `false` across the
/// content box margins. Caller
/// (`src/ui/preview_window/pin_input.rs::pinned_audio_control_press`) must reject `duration ==
/// None` first: a durationless card draws a chase block and has no seek target.
pub(crate) fn bar_share_at(
    x: i32,
    y: i32,
    width: u32,
    dpi: u32,
    options: AudioPreviewOptions,
    controls: bool,
) -> Option<f64> {
    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }

    let share = TextMetrics::new(dc, dpi, options.font_scale_percent).and_then(|metrics| {
        let row = bar_row(&metrics);
        let boxes = control_boxes(&metrics, width, controls);
        let left = boxes.map_or(metrics.padding, |boxes| boxes.bar.left);
        let right = boxes.map_or(width as i32 - metrics.padding, |boxes| boxes.bar.right);
        let across = right - left;

        // No width -> no bar (empty page draws `bar.width == 0`); refuse the press.
        if across <= 0 {
            return None;
        }

        if !bar_band(row, left, right, &metrics).contains(x, y) {
            return None;
        }

        Some(((x - left) as f64 / across as f64).clamp(0.0, 1.0))
    });

    unsafe {
        let _ = DeleteDC(dc);
    }

    share
}

/// Which pinned-card control `(x, y)` hits, or `None` (always `None` when `controls == false`: a
/// hover card has no controls).
///
/// ORDER: `CardBoxes::window_button_at` (AlwaysOnTop, Detach, Minimize, Close on `hit` boxes —
/// answered even when `window_buttons` is false), then Volume, Previous, Play, Next, then Seek via
/// `bar_band` last (a band, not a box). Window-button hit boxes reach `y == 0` and down by
/// `WINDOW_BUTTON_CUSHION_PIXELS` into the name line, so they are tested first (they act on the
/// window, not the card row); Volume is the pin's own control, tested before transport row buttons
/// like `src/text/pin_chrome/transport.rs::transport_part_at` tests Volume/Fps before Play/Seek.
/// Boxes are rebuilt from `src/text/audio_preview/page.rs::control_boxes` (same arithmetic as
/// `build_page`) — never cache coordinate sets.
pub(crate) fn control_at(
    x: i32,
    y: i32,
    width: u32,
    dpi: u32,
    options: AudioPreviewOptions,
    controls: bool,
) -> Option<CardControl> {
    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }

    let found = TextMetrics::new(dc, dpi, options.font_scale_percent).and_then(|metrics| {
        let boxes = control_boxes(&metrics, width, controls)?;
        let row = bar_row(&metrics);

        // Order: window buttons first, then Volume, Previous, Play, Next; Seek band last.
        boxes
            .window_button_at(x, y)
            .or_else(|| {
                boxes
                    .rect(CardControl::Volume)
                    .filter(|rect| holds(*rect, x, y))
                    .map(|_| CardControl::Volume)
            })
            .or_else(|| {
                boxes
                    .rect(CardControl::Previous)
                    .filter(|rect| holds(*rect, x, y))
                    .map(|_| CardControl::Previous)
            })
            .or_else(|| {
                boxes
                    .rect(CardControl::Play)
                    .filter(|rect| holds(*rect, x, y))
                    .map(|_| CardControl::Play)
            })
            .or_else(|| {
                boxes
                    .rect(CardControl::Next)
                    .filter(|rect| holds(*rect, x, y))
                    .map(|_| CardControl::Next)
            })
            .or_else(|| {
                bar_band(row, boxes.bar.left, boxes.bar.right, &metrics)
                    .contains(x, y)
                    .then_some(CardControl::Seek)
            })
    });

    unsafe {
        let _ = DeleteDC(dc);
    }

    found
}

/// `CardBoxes::rect(control)` in card pixels: drawn box for Previous/Play/Next/Volume, `hit` box
/// for the four window buttons (`WindowButtonBox`), the bar's own `BAR_PIXELS` box for Seek (the
/// press band is wider; see `bar_band` / `control_hit_boxes`). `None` when `controls == false`
/// (hover card) or GDI metrics are unavailable. Callers include
/// `src/ui/preview_window/pin_bubble.rs::pinned_minimize_box` (Minimize hit box sets bubble
/// position), `src/ui/preview_window/pin_input.rs::pinned_audio_volume_button` (popup anchor) and
/// `src/ui/preview_window/pin_lifecycle.rs::pin_audio_command_bar_band`.
pub(crate) fn control_box(
    control: CardControl,
    width: u32,
    dpi: u32,
    options: AudioPreviewOptions,
    controls: bool,
) -> Option<RECT> {
    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }

    let box_of = TextMetrics::new(dc, dpi, options.font_scale_percent)
        .and_then(|metrics| control_boxes(&metrics, width, controls))
        .and_then(|boxes| boxes.rect(control));

    unsafe {
        let _ = DeleteDC(dc);
    }

    box_of
}

/// Number of `control_hit_boxes` slots: 4 window buttons + Volume + Previous + Play + Next + Seek
/// band = 9 (`src/app/seam.rs::PIN_BUTTONS` is 10: these 9 plus the caption strip slot).
pub(crate) const CARD_CONTROL_BOXES: usize = 9;

/// All pinned-card hit boxes in card pixels: `[AlwaysOnTop, Detach, Minimize, Close, Volume,
/// Previous, Play, Next, Seek]` — same slot order as `control_at` falls through (window cluster
/// first, then row). Uses `src/text/audio_preview/page.rs::control_boxes` + `bar_band`; Seek is
/// the wider band, not `CardBoxes::bar`. Caller: `src/ui/preview_window/pin_lifecycle.rs::pin_audio_control_rects` ->
/// `src/ui/preview_window.rs::publish_pin_button_boxes` -> `src/app/seam.rs::pin_button_covers`
/// (Explorer hook `src/shell/explorer_hook/pin_watch.rs` cannot lay out geometry itself).
/// Failure to create DC/metrics returns `[None; CARD_CONTROL_BOXES]`.
pub(crate) fn control_hit_boxes(
    width: u32,
    dpi: u32,
    options: AudioPreviewOptions,
) -> [Option<RECT>; CARD_CONTROL_BOXES] {
    let mut boxes = [None; CARD_CONTROL_BOXES];

    // SAFETY: memory DC used only for font measurement; nothing is drawn into it; freed below.
    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return boxes;
    }

    if let Some(metrics) = TextMetrics::new(dc, dpi, options.font_scale_percent) {
        if let Some(row) = control_boxes(&metrics, width, true) {
            let band = bar_band(bar_row(&metrics), row.bar.left, row.bar.right, &metrics);

            boxes = [
                Some(row.always_on_top.hit),
                Some(row.detach.hit),
                Some(row.minimize.hit),
                Some(row.close.hit),
                row.rect(CardControl::Volume),
                row.rect(CardControl::Previous),
                row.rect(CardControl::Play),
                row.rect(CardControl::Next),
                Some(RECT {
                    left: band.left,
                    top: band.top,
                    right: band.right,
                    bottom: band.bottom,
                }),
            ];
        }
    }

    // SAFETY: frees the DC created above exactly once.
    unsafe {
        let _ = DeleteDC(dc);
    }

    boxes
}

/// Facts for a track in drawn order: Format (`codec` or uppercased extension), Reading (rate),
/// Note (channels), Reading (bitrate), Note (size). Optional fields omitted; size always present.
pub(crate) fn facts_of(track: &Track, path: &Path) -> Vec<Fact> {
    let mut facts = vec![Fact {
        text: track
            .codec
            .clone()
            .unwrap_or_else(|| extension_of(path).to_uppercase()),
        kind: FactKind::Format,
    }];

    if let Some(rate) = track.rate {
        facts.push(Fact {
            text: rate_label(rate),
            kind: FactKind::Reading,
        });
    }
    if let Some(channels) = track.channels {
        facts.push(Fact {
            text: channel_label(channels),
            kind: FactKind::Note,
        });
    }
    if let Some(bitrate) = track.bitrate {
        facts.push(Fact {
            text: bitrate_label(bitrate),
            kind: FactKind::Reading,
        });
    }
    facts.push(Fact {
        text: size_label(path),
        kind: FactKind::Note,
    });

    facts
}

/// Human-readable file size: `{bytes / BYTES_IN_A_MEGABYTE:.1} MB`; metadata failure maps to 0
/// bytes -> `0.0 MB`. Also used by the playlist row (`src/text/pin_chrome/playlist.rs`).
pub(crate) fn size_label(path: &Path) -> String {
    let bytes = std::fs::metadata(path).map(|meta| meta.len()).unwrap_or(0);

    format!("{:.1} MB", bytes as f64 / BYTES_IN_A_MEGABYTE)
}

/// Card heading: `Path::file_stem()` (falls back to `file_name()`, then empty). Extension is
/// dropped because `FactKind::Format` already names it; dot-only names like `.flac` are kept whole
/// per `Path::file_stem` semantics. Shared by paint and `NameScroll::of` so both measure the same
/// text.
pub(crate) fn name_of(path: &Path) -> String {
    path.file_stem()
        .filter(|stem| !stem.is_empty())
        .or_else(|| path.file_name())
        .map(|name| name.to_string_lossy().to_string())
        .unwrap_or_default()
}

/// Extension without the dot; `audio` when the path has none (uppercased by `facts_of`).
pub(crate) fn extension_of(path: &Path) -> String {
    path.extension()
        .map(|extension| extension.to_string_lossy().to_string())
        .unwrap_or_else(|| "audio".to_string())
}

/// Sample-rate label in kHz: rounded to 2 decimals, then printed with 0, 1 or 2 decimals
/// (`48 kHz`, `44.1 kHz`, `22.05 kHz`). UNIT: input Hz.
pub(crate) fn rate_label(rate: u32) -> String {
    let khz = rate as f64 / 1000.0;
    let rounded = (khz * 100.0).round() / 100.0;

    if rounded.fract() == 0.0 {
        format!("{rounded:.0} kHz")
    } else if (rounded * 10.0).fract() == 0.0 {
        format!("{rounded:.1} kHz")
    } else {
        format!("{rounded:.2} kHz")
    }
}

/// Channel label: 0 -> `""`, 1 -> `mono`, 2 -> `stereo`, 6 -> `5.1`, 8 -> `7.1`, else `<n> ch`.
pub(crate) fn channel_label(channels: u16) -> String {
    match channels {
        0 => String::new(),
        1 => "mono".to_string(),
        2 => "stereo".to_string(),
        6 => "5.1".to_string(),
        8 => "7.1".to_string(),
        channels => format!("{channels} ch"),
    }
}

/// Bitrate label: `>= 1000` -> rounded `<n> kbps`, else `<n> bps`. UNIT: input bits/second.
pub(crate) fn bitrate_label(bitrate: u32) -> String {
    if bitrate >= 1000 {
        format!("{} kbps", (bitrate as f64 / 1000.0).round() as u64)
    } else {
        format!("{bitrate} bps")
    }
}

/// Clock label: `H:MM:SS` when `>= 1h`, else `M:SS`; negative clamped to 0, fractional seconds
/// truncated. UNIT: input seconds.
pub(crate) fn clock(seconds: f64) -> String {
    let total = seconds.max(0.0) as u64;
    let (hours, minutes, seconds) = (total / 3600, (total % 3600) / 60, total % 60);

    if hours > 0 {
        format!("{hours}:{minutes:02}:{seconds:02}")
    } else {
        format!("{minutes}:{seconds:02}")
    }
}
