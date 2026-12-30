//! Pinned caption strip: the bar, its buttons, and the written line (read-only pill, name, facts).
//!
//! ORDER: `CaptionButton` order is left-to-right = give-up order as width shrinks (from the left);
//! `Close` is last to go. Window controls (`Minimize`, optional `Maximize`, `Close`) sit at the
//! right edge where Windows puts them; pin actions (`Previous`, `Next`, optional `FullMode`,
//! `OpenWith`, `OpenWithList`, `AlwaysOnTop`, `Detach`) are packed to their left in the same
//! width (`BUTTON_PIXELS` scaled; see `button_boxes`), so window controls never move when a pin
//! button is added.
//!
//! As width shrinks: the name is ellipsized (`fit_text_with`), the Read-only pill is dropped
//! (`title_fits_beside_pill`), the name is dropped (`title_fits`), then buttons drop one at a time
//! from the left (`Previous` first, `Close` last). Any width > 0 is still a caption (`caption_fits`):
//! the bare bar + hairline with no buttons.
//!
//! `paint_caption` caches the sealed strip bytes in `CAPTION_STRIP` and copies them when every
//! input matches (pinned windows repaint at frame rate for the playhead, which lives on the bar,
//! not here). Tooltips are not painted here: `caption_tooltip_text` gives the wording and
//! `src/ui/preview_window/paint.rs::paint_pin_tooltip` places the panel over the media below the
//! strip (see `src/text/pin_chrome/bubble.rs::tooltip_layout`).

use super::info_panel::paint_captioned_fact;
use super::lucide::{self, LucideIcon};
use super::page_marks::READ_ONLY_PILL_GAP_PIXELS;
use super::primitives::{
    caption_style, draw_chevron, draw_cross, draw_detached_window, draw_open_with_list,
    draw_pin_top, fill_box, measure_text, stroke_box, surface_pixels, ChromePalette, DpiScale,
    GdiTextMeasurer, TextMeasurer, GLYPH_PIXELS, GLYPH_STROKE_PIXELS,
};
use crate::text::text_paint::{self, DibSurface};
use std::cell::RefCell;
use windows::Win32::Foundation::{RECT, SIZE};
use windows::Win32::Graphics::Gdi::{GetTextExtentPoint32W, SelectObject};

/// Minimum logical-pixel title room for a caption to show the name at all: narrower than this
/// the name is dropped rather than shown as a stub (`title_fits`, `title_fits_beside_pill`).
/// Compared after DPI scaling (`text_paint::scaled(TITLE_MIN_PIXELS, scale)`); deliberately
/// unmeasured so the fit question costs no font create / `GetTextExtentPoint32W` / delete.
pub(super) const TITLE_MIN_PIXELS: f32 = 42.0;

/// Caption button width in logical px (Windows 11 caption button width); DPI-scaled by
/// `button_boxes`/`button_strip` (`max(1)`), never shrunk.
pub(super) const BUTTON_PIXELS: f32 = 46.0;

/// Horizontal padding in logical px at both ends of a caption's or hover bar's written line;
/// also the loading arc's left offset.
const TITLE_PADDING_PIXELS: f32 = 12.0;

/// Loading arc geometry in logical px at the caption's own scale: ring radius, stroke, halo, and
/// the gap the name keeps after the arc's box. Smaller than the band arc
/// (`src/ui/preview_window/loading_paint.rs::PIN_ARC_RADIUS` = 20) because a caption row is
/// only 30 logical px (`src/ui/preview_window/pin_chrome_layout.rs::PIN_CAPTION_PIXELS`).
const SPINNER_RADIUS_PIXELS: f32 = 7.0;
const SPINNER_STROKE_PIXELS: f32 = 2.0;
const SPINNER_HALO_PIXELS: f32 = 2.0;
const SPINNER_GAP_PIXELS: f32 = 6.0;

/// Half-side of the loading arc's walked box in scaled px: `(radius + stroke + halo + 1) * scale`
/// (the extra 1 is the fade-out edge), matching `src/ui/preview_window/loading_paint.rs::PIN_ARC_REACH`.
fn spinner_reach(scale: f32) -> f32 {
    (SPINNER_RADIUS_PIXELS + SPINNER_STROKE_PIXELS + SPINNER_HALO_PIXELS + 1.0) * scale
}

/// Scaled px inset added to the written line's `left` while a loading arc is up: arc box width
/// (`2 * spinner_reach`) + `SPINNER_GAP_PIXELS`; `0` when `loading` is `None`. `loading` is only
/// tested for `Some` (angle ignored).
fn spinner_inset(loading: Option<f32>, scale: f32) -> i32 {
    if loading.is_some() {
        text_paint::scaled(
            (spinner_reach(1.0) * 2.0 + SPINNER_GAP_PIXELS) as i32,
            scale,
        )
    } else {
        0
    }
}

/// Paint the loading arc at the left of the caption's written line at `angle` (radians).
/// GOTCHA: same geometry/easing as the band arc (`src/ui/preview_window/loading_paint.rs::paint_pin_spinner`):
/// 270-degree sweep (`PI * 1.5`) with `t^2` ease-in, walked over the arc box; colours are
/// `palette.foreground` ink, `palette.hover(0.18)` halo, `palette.background` base.
/// Writes only the 3 BGRA colour channels; `paint_caption` seals alpha to 255 after `paint_title`.
fn paint_loading_arc(surface: &DibSurface, palette: &ChromePalette, angle: f32, scale: f32) {
    let width = surface.width as i32;
    let height = surface.height as i32;
    let reach = spinner_reach(scale);
    let padding = text_paint::scaled(TITLE_PADDING_PIXELS as i32, scale) as f32;
    let centre_x = padding + reach;
    let centre_y = height as f32 / 2.0;
    let radius = SPINNER_RADIUS_PIXELS * scale;
    let stroke = SPINNER_STROKE_PIXELS * scale;
    let halo_width = SPINNER_HALO_PIXELS * scale;

    let halo = palette.hover(0.18);
    let background = palette.background;
    let foreground = palette.foreground;

    let length = surface.width as usize * surface.height as usize * 4;
    let pixels = unsafe { std::slice::from_raw_parts_mut(surface_pixels(surface), length) };

    let two_pi = std::f32::consts::PI * 2.0;
    let arc_length = std::f32::consts::PI * 1.5;

    let left = (centre_x - reach).max(0.0) as i32;
    let right = (centre_x + reach).min(width as f32 - 1.0) as i32;
    let top = (centre_y - reach).max(0.0) as i32;
    let bottom = (centre_y + reach).min(height as f32 - 1.0) as i32;

    for y in top..=bottom {
        for x in left..=right {
            let dx = x as f32 + 0.5 - centre_x;
            let dy = y as f32 + 0.5 - centre_y;
            let dist = (dx * dx + dy * dy).sqrt();

            let ring_dist = (dist - radius).abs();
            if ring_dist > stroke + halo_width {
                continue;
            }

            let turned = (dy.atan2(dx) - angle).rem_euclid(two_pi);
            if turned > arc_length {
                continue;
            }

            let t = turned / arc_length;
            let t_smooth = t * t;
            let arc = (1.0 - (ring_dist - stroke + 1.0).max(0.0)).clamp(0.0, 1.0) * t_smooth;
            let wash =
                (1.0 - (ring_dist - stroke).max(0.0) / halo_width).clamp(0.0, 1.0) * t_smooth;

            let index = (y as usize * width as usize + x as usize) * 4;
            let Some(pixel) = pixels.get_mut(index..index + 4) else {
                continue;
            };
            // Surface is BGRA; palette colours are RGB triples, so channel c reads palette[2 - c].
            for channel in 0..3 {
                let ink = f32::from(foreground[2 - channel]);
                let shade = f32::from(halo[2 - channel]);
                let base = f32::from(background[2 - channel]);
                pixel[channel] =
                    (ink * arc + shade * wash * (1.0 - arc) + base * (1.0 - arc) * (1.0 - wash))
                        .clamp(0.0, 255.0) as u8;
            }
        }
    }
}

/// Width in px of `text` in the caption face at `dpi`, through the same font the caption draws
/// in; `0` for empty text. Used for caption tooltip panels
/// (`src/ui/preview_window/paint.rs::paint_pin_tooltip`), where fixed-width guesses clip long
/// names.
pub(crate) fn measure_caption_text(surface: &DibSurface, text: &str, dpi: u32) -> i32 {
    if text.is_empty() {
        return 0;
    }

    measure_text(
        surface,
        &caption_style([0, 0, 0]),
        text,
        super::primitives::DpiScale::from_dpi(dpi).factor(),
    )
}

/// Caption buttons. Enum order = left-to-right = give-up order as width shrinks (a caption keeps
/// a suffix of `caption_button_kinds`; `Close` last).
///
/// Window controls (`Minimize`, optional `Maximize` drawing restore when maximized, `Close`) sit
/// at the right edge where Windows puts them. Pin buttons are packed to their left: `Previous` and
/// `Next` walk the pinned folder (`src/ui/preview_window/pin_navigation.rs::list_for` / `step_to`),
/// `FullMode` toggles a document's viewer mode, `OpenWith` / `OpenWithList` hand the file out,
/// `AlwaysOnTop` and `Detach` report/press window states.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum CaptionButton {
    /// Previous file in the pin's walk order (`PinCommand::PreviousFile` ->
    /// `src/ui/preview_window/pin_walk.rs::step_pinned_file`; order from
    /// `src/ui/preview_window/pin_navigation.rs::list_for`, shuffled when the pin's shuffle is on).
    Previous,
    /// Next file in the same walk order (`PinCommand::NextFile` -> `step_pinned_file`).
    Next,
    /// Toggle this document pin between the full Chromium viewer and the single rendered page:
    /// the caption button for `Document -> Pin Mode -> Full Mode` (see docs/tray.md), offered
    /// only for document kinds (`src/ui/preview_window/pin_bubble.rs::a_document_kind`; box exists
    /// only when `Caption::full_mode` is `Some`). Sits left of `OpenWith`; highlighted in Full
    /// Mode in `palette.number` ink like AlwaysOnTop when kept on top, faded at rest in normal mode.
    FullMode,
    /// Open the pinned file with the Shell's default handler (`open_path_with_default_app`) and
    /// end the pin (`src/ui/preview_window/pin_input.rs` press release).
    OpenWith,
    /// Show the Shell's `Open with` list (`show_open_with_dialog`) instead of the default handler,
    /// then end the pin; the only route to a second program when the default is wrong.
    OpenWithList,
    /// Keep the pinned window on top of all other windows; highlighted in `palette.number` ink
    /// while on, faded while off.
    AlwaysOnTop,
    /// Hand this window to a process of its own, where the file is nobody's preview: detached
    /// windows run no hover/listing/Explorer-watch roads (see `src/ui/preview_window/pin_detach.rs`
    /// and `src/app/detach.rs`). Sits after the pin's other buttons and before the window's own
    /// three: it is the road out of being a pin.
    Detach,
    Minimize,
    Maximize,
    Close,
}

/// Everything `paint_caption` draws from. Every field plus the palette's `background`,
/// `foreground`, `accent`, `number`, `dark` and `dpi`/surface size are the `CaptionStrip` cache
/// key (`CaptionStrip::painted_from`); adding a drawn input means adding it there too.
pub(crate) struct Caption<'a> {
    pub(crate) title: &'a str,
    /// Facts after `title` (e.g. `Image · 2.0 KB`), formatted by
    /// `src/ui/preview_window/pin_info.rs::detail_in` from `Information -> Verbosity -> Pin Mode`
    /// (`PinInfoMode::FilenameOnly` yields empty). Drawn in `palette.number` after
    /// `TITLE_DETAIL_SEPARATOR`; cut with `…` to the remaining room, or omitted for the tooltip
    /// when the name overflows (`caption_text_layout`).
    pub(crate) detail: &'a str,
    pub(crate) maximized: bool,
    /// True when the pin shows a text page (text preview, including an archive listing; see
    /// `src/ui/preview_window/paint.rs::pinned_read_only`), which makes the caption draw the
    /// `Read only` pill (`src/text/pin_chrome/page_marks.rs::paint_read_only_pill`). Not a config
    /// setting: a page is a view of a file and no keystroke changes it.
    pub(crate) read_only: bool,
    /// Whether `Maximize` is offered (`pin.frame != PinFrame::None`; see
    /// `src/ui/preview_window/pin_geometry.rs::pin_frame`). Audio cards are `PinFrame::None` (no
    /// maximize box, only Minimize + Close among window controls).
    pub(crate) maximizable: bool,
    /// Whether `Detach` accepts presses. False for a detached window
    /// (`src/app/detach.rs::is_detached`): the box stays in place as a spent state, drawn in
    /// `palette.number` ink and ignoring hover/press (`paint_button`);
    /// `src/ui/preview_window/pin_input.rs::caption_button_at` returns `None` for it and
    /// `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window` also returns early.
    pub(crate) detachable: bool,
    /// State shown by `AlwaysOnTop`: highlighted in `palette.number` ink when true, faded when
    /// false.
    pub(crate) always_on_top: bool,
    /// Whether the pin offers the `FullMode` button and which mode its document is in: `Some(true)`
    /// = full mode (highlighted), `Some(false)` = single page (faded at rest, live toggle), `None` = kind
    /// without a full-mode toggle (no `FullMode` box built at all).
    pub(crate) full_mode: Option<bool>,
    /// Button under the pointer (wash only when `offered`; see `paint_button`).
    pub(crate) hovered: Option<CaptionButton>,
    /// Button held down (stronger wash; see `paint_button`).
    pub(crate) pressed: Option<CaptionButton>,
    /// Loading arc angle in radians while the pin waits for a file
    /// (`src/ui/preview_window/loading_paint.rs::pin_arc_angle`), else `None`. Drawn in the
    /// caption because a Full Mode viewer covers the band's own arc; `Some` shifts the written
    /// line right by `spinner_inset`.
    pub(crate) loading: Option<f32>,
}

/// Ordered caption button kinds for the enabled flags, left to right: `Previous`, `Next`,
/// `FullMode` (only when `full_mode_offered`), `OpenWith`, `OpenWithList`, `AlwaysOnTop`,
/// `Detach`, `Minimize`, `Maximize` (only when `maximizable`), `Close`.
///
/// Single source of truth for order: `button_boxes` keeps a suffix of this slice, so this order
/// reversed is the give-up order from the left (`Close` last), and `full_kind_count` counts it.
fn caption_button_kinds(maximizable: bool, full_mode_offered: bool) -> &'static [CaptionButton] {
    const MAXIMIZABLE_KINDS: [CaptionButton; 10] = [
        CaptionButton::Previous,
        CaptionButton::Next,
        CaptionButton::FullMode,
        CaptionButton::OpenWith,
        CaptionButton::OpenWithList,
        CaptionButton::AlwaysOnTop,
        CaptionButton::Detach,
        CaptionButton::Minimize,
        CaptionButton::Maximize,
        CaptionButton::Close,
    ];
    const MAXIMIZABLE_KINDS_NO_FULL_MODE: [CaptionButton; 9] = [
        CaptionButton::Previous,
        CaptionButton::Next,
        CaptionButton::OpenWith,
        CaptionButton::OpenWithList,
        CaptionButton::AlwaysOnTop,
        CaptionButton::Detach,
        CaptionButton::Minimize,
        CaptionButton::Maximize,
        CaptionButton::Close,
    ];
    const KINDS: [CaptionButton; 9] = [
        CaptionButton::Previous,
        CaptionButton::Next,
        CaptionButton::FullMode,
        CaptionButton::OpenWith,
        CaptionButton::OpenWithList,
        CaptionButton::AlwaysOnTop,
        CaptionButton::Detach,
        CaptionButton::Minimize,
        CaptionButton::Close,
    ];
    const KINDS_NO_FULL_MODE: [CaptionButton; 8] = [
        CaptionButton::Previous,
        CaptionButton::Next,
        CaptionButton::OpenWith,
        CaptionButton::OpenWithList,
        CaptionButton::AlwaysOnTop,
        CaptionButton::Detach,
        CaptionButton::Minimize,
        CaptionButton::Close,
    ];

    match (maximizable, full_mode_offered) {
        (true, true) => &MAXIMIZABLE_KINDS,
        (true, false) => &MAXIMIZABLE_KINDS_NO_FULL_MODE,
        (false, true) => &KINDS,
        (false, false) => &KINDS_NO_FULL_MODE,
    }
}

/// Number of buttons when all fit (`caption_button_kinds(...).len()`); `buttons_fit` compares
/// `button_boxes(...).len()` against it.
fn full_kind_count(maximizable: bool, full_mode_offered: bool) -> usize {
    caption_button_kinds(maximizable, full_mode_offered).len()
}

/// The buttons a caption's width has room for: a suffix of `caption_button_kinds` taken from the
/// right, `capacity = (width / button).max(0)` slots wide.
///
/// CONTRACT: boxes are caption-local (`x` from strip left), full strip height, packed against the
/// right edge with no gaps; every box is `button` px wide where
/// `button = DpiScale::from_dpi(dpi).scaled(BUTTON_PIXELS as i32).max(1)` (Windows 11 button
/// width, never shrunk because close is reached by position). Overflow drops buttons from the left
/// end of `caption_button_kinds` one at a time (`Previous` first, `Close` last). `capacity == 0` ->
/// empty `Vec`; `paint_caption` still draws the bare bar + hairline.
///
/// A non-maximizable caption (`maximizable == false`, e.g. a sound card) has no `Maximize` kind:
/// `Close` keeps the right edge, `Minimize` slides into the vacated slot, the rest anchors to the
/// right edge; the button never leaves a hole.
pub(crate) fn button_boxes(
    width: i32,
    height: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
) -> Vec<CaptionButtonBox> {
    let kinds = caption_button_kinds(maximizable, full_mode_offered);
    // One width for every button, scaled once; all boxes are this wide regardless of kind.
    let button = super::primitives::DpiScale::from_dpi(dpi)
        .scaled(BUTTON_PIXELS as i32)
        .max(1);
    let capacity = (width / button).max(0) as usize;
    if capacity == 0 {
        return Vec::new();
    }

    let kept = &kinds[kinds.len() - capacity.min(kinds.len())..];

    kept.iter()
        .enumerate()
        .map(|(index, kind)| {
            let from_the_right = kept.len() as i32 - 1 - index as i32;
            let right = width - from_the_right * button;
            CaptionButtonBox {
                kind: *kind,
                rect: RECT {
                    left: right - button,
                    top: 0,
                    right,
                    bottom: height,
                },
            }
        })
        .collect()
}

/// Whether `button_boxes` keeps every button for these flags (`capacity >=` all kinds). Required
/// by `title_fits`/`title_fits_beside_pill` so a name never returns while buttons are still being
/// dropped (a title bar whose buttons shift under a hand during a drag).
pub(super) fn buttons_fit(
    width: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
) -> bool {
    button_boxes(width, 1, dpi, maximizable, full_mode_offered).len()
        == full_kind_count(maximizable, full_mode_offered)
}

/// The kept buttons as one rectangle, in caption-local coordinates: `left = width - kept * button`,
/// `right = width`, `top = 0`, `bottom = height`; `None` when `kept == 0`.
///
/// Must stay the same count/edge as `button_boxes` (same `width / button`, same suffix): published
/// as one seam box by `src/ui/preview_window.rs::publish_pin_button_boxes` so the Explorer hook
/// (`src/app/seam.rs::pin_button_covers`) does not read a press on a caption button as a click
/// through to the listing; the hook cannot build the `Vec` in its callback.
pub(crate) fn button_strip(
    width: i32,
    height: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
) -> Option<RECT> {
    let button = super::primitives::DpiScale::from_dpi(dpi)
        .scaled(BUTTON_PIXELS as i32)
        .max(1);
    let kept = ((width / button).max(0) as usize)
        .min(caption_button_kinds(maximizable, full_mode_offered).len());
    if kept == 0 {
        return None;
    }

    Some(RECT {
        left: width - kept as i32 * button,
        top: 0,
        right: width,
        bottom: height,
    })
}

/// One caption button and its box in caption-local coordinates (`0..=height` tall).
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) struct CaptionButtonBox {
    pub(crate) kind: CaptionButton,
    pub(crate) rect: RECT,
}

/// Which button a point in caption-local coordinates is on, if any (`left <= x < right`,
/// `top <= y < bottom`, first match in `button_boxes` order). Same geometry as `paint_caption`.
pub(crate) fn button_at(
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
) -> Option<CaptionButton> {
    button_boxes(width, height, dpi, maximizable, full_mode_offered)
        .into_iter()
        .find(|button| {
            x >= button.rect.left
                && x < button.rect.right
                && y >= button.rect.top
                && y < button.rect.bottom
        })
        .map(|button| button.kind)
}

/// Horizontal room for the caption name, caption-local px: leftmost kept button's `rect.left` (or
/// `width` when no buttons fit) minus `2 * TITLE_PADDING_PIXELS` scaled; may be negative.
/// Built from `button_boxes` so it agrees with the drawn row; does not subtract the Read-only
/// pill (`title_room_beside_pill`) or the loading-arc inset (`spinner_inset`).
pub(crate) fn title_room(width: i32, dpi: u32, maximizable: bool, full_mode_offered: bool) -> i32 {
    // height = 1 is a stand-in: only rect.left is read below, and button height is always the strip height.
    let buttons = button_boxes(width, 1, dpi, maximizable, full_mode_offered);
    let right = buttons
        .iter()
        .map(|button| button.rect.left)
        .min()
        .unwrap_or(width);

    right - 2 * super::primitives::DpiScale::from_dpi(dpi).scaled(TITLE_PADDING_PIXELS as i32)
}

/// Title room beside the Read-only pill using caller-supplied `measurer` and `dpi`: `title_room`
/// minus pill width (`src/text/pin_chrome/page_marks.rs::read_only_pill_width_with`) minus
/// `2 * READ_ONLY_PILL_GAP_PIXELS` scaled. Test seam (`#[allow(dead_code)]`; exercised by
/// `src/text/pin_chrome/tests.rs`).
#[allow(dead_code)]
pub(crate) fn title_room_beside_pill_with(
    width: i32,
    dpi: super::primitives::DpiScale,
    maximizable: bool,
    full_mode_offered: bool,
    measurer: &impl super::primitives::TextMeasurer,
) -> i32 {
    let pill = super::page_marks::read_only_pill_width_with(measurer, dpi)
        + 2 * dpi.scaled(READ_ONLY_PILL_GAP_PIXELS as i32);

    title_room(width, dpi.dpi(), maximizable, full_mode_offered) - pill
}

/// `title_room_beside_pill_with` using the cached GDI pill width
/// (`src/text/pin_chrome/page_marks.rs::read_only_pill_width_cached`), cheap on press/hover roads.
pub(crate) fn title_room_beside_pill(
    width: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
) -> i32 {
    let dpi = super::primitives::DpiScale::from_dpi(dpi);
    let pill = super::page_marks::read_only_pill_width_cached(dpi)
        + 2 * dpi.scaled(READ_ONLY_PILL_GAP_PIXELS as i32);

    title_room(width, dpi.dpi(), maximizable, full_mode_offered) - pill
}

/// Whether a caption can be shown at all: `width > 0` (`_dpi`/`_maximizable` kept for call-site
/// symmetry only).
///
/// A caption never gives itself up for being narrow. Narrowing order: name ellipsized while its
/// room allows (`caption_text_layout`), Read-only pill dropped (`title_fits_beside_pill`), name
/// dropped (`title_fits`), buttons dropped one at a time from the left (`Previous` first, `Close`
/// last; `button_boxes`). Any width > 0 still yields a caption (`caption_fits` true):
/// `paint_caption` draws the bare bar + hairline when nothing fits.
///
/// RAMIFICATION: called from both paint (`src/ui/preview_window/paint.rs::pinned_paint`,
/// `src/ui/preview_window/pin_chrome_strips.rs`) and press/hit roads
/// (`src/ui/preview_window/pin_input.rs::pinned_caption_geometry`,
/// `src/ui/preview_window.rs::publish_pin_button_boxes`); all callers must agree on the answer.
pub(crate) fn caption_fits(width: i32, _dpi: u32, _maximizable: bool) -> bool {
    width > 0
}

/// Whether the caption has room to show the name at all: `buttons_fit` AND scaled `title_room`
/// at least scaled `TITLE_MIN_PIXELS`. Narrower drops the name entirely rather than showing a stub
/// (`caption_text_layout_with`).
pub(crate) fn title_fits(width: i32, dpi: u32, maximizable: bool, full_mode_offered: bool) -> bool {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let least = text_paint::scaled(TITLE_MIN_PIXELS as i32, scale);

    buttons_fit(width, dpi, maximizable, full_mode_offered)
        && title_room(width, dpi, maximizable, full_mode_offered) >= least
}

/// `title_fits` with the Read-only pill's room removed (`title_room_beside_pill`): requires
/// `buttons_fit` and room >= scaled `TITLE_MIN_PIXELS`. The pill is drawn only while this holds
/// (`caption_text_layout_with`); a caption too narrow for name + pill keeps the name and drops
/// the pill.
pub(super) fn title_fits_beside_pill(
    width: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
) -> bool {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let least = text_paint::scaled(TITLE_MIN_PIXELS as i32, scale);

    buttons_fit(width, dpi, maximizable, full_mode_offered)
        && title_room_beside_pill(width, dpi, maximizable, full_mode_offered) >= least
}

/// Separator between `title` and `detail` (also between facts in captioned info panels): space,
/// middle dot, space. Its own `CaptionTextRun` so `caption_text_layout_with` emits it only when
/// a detail run follows it.
const TITLE_DETAIL_SEPARATOR: &str = " · ";

/// One laid-out caption run: fitted `text`, `left` column and measured `width` in caption-local
/// px. Pointer hit tests (`part_at`) and tooltip anchors (`run_anchor`) use
/// `left..left + width`, not the remaining strip.
#[derive(Clone, Debug)]
pub(crate) struct CaptionTextRun {
    pub(crate) text: String,
    pub(crate) left: i32,
    pub(crate) width: i32,
}

/// Which part of a caption's written line a point is on (`part_at`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum CaptionTextPart {
    /// The file's name run; also the empty title room of a caption narrowed past its name, where
    /// the pointer asks for name and facts together (`tooltip_part_at`, `caption_tooltip_text`).
    Filename,
    /// Separator or facts after the name: one hit handle for both (`part_at`, `run_anchor`).
    Detail,
}

/// Laid-out geometry of a caption's written line: pill, runs, and hit flags shared by painter and
/// pointer so hover tooltips / right-click rows agree with the glyphs.
/// XREF: `caption_text_layout`, `src/ui/preview_window/pin_input.rs::pinned_caption_text_layout`,
/// `src/text/pin_chrome/caption.rs::paint_caption`.
#[derive(Clone, Debug)]
pub(crate) struct CaptionTextLayout {
    /// Read-only pill box, caption-local px, when drawn.
    pub(crate) pill: Option<RECT>,
    pub(crate) left: i32,
    pub(crate) right: i32,
    pub(crate) top: i32,
    pub(crate) cell: i32,
    pub(crate) height: i32,
    pub(crate) title: Option<CaptionTextRun>,
    pub(crate) separator: Option<CaptionTextRun>,
    pub(crate) detail: Option<CaptionTextRun>,
    /// True when the whole `detail` is drawn (also true when `detail` is empty). False when facts
    /// were cut or omitted; `tooltip_part_at` then makes the name owe the whole line.
    pub(crate) detail_complete: bool,
    /// Right edge of the room the written line had: leftmost button's `rect.left`, or the
    /// read-only pill's left edge when one stands. A caption narrowed past its name draws no run;
    /// the empty strip `0..name_right` is still the title room (`tooltip_part_at`).
    pub(crate) name_right: i32,
    /// Whether there was any written line (`title` or `detail` non-empty). A caption too narrow
    /// to draw it still owes the line to the pointer over its empty title room.
    pub(crate) line_present: bool,
}

impl Default for CaptionTextLayout {
    fn default() -> Self {
        Self {
            pill: None,
            left: 0,
            right: 0,
            top: 0,
            cell: 0,
            height: 0,
            title: None,
            separator: None,
            detail: None,
            detail_complete: true,
            name_right: 0,
            line_present: false,
        }
    }
}

impl CaptionTextLayout {
    /// Which part of the written line a point (caption-local px) is on.
    /// CONTRACT: `y` is tested against `0..height.max(1)` (whole caption row, not the font cell);
    /// `x` against each run's `left..left + width.max(0)` (title first, then detail, separator);
    /// `None` past a short run's end or outside the row.
    pub(crate) fn part_at(&self, x: i32, y: i32) -> Option<CaptionTextPart> {
        if y < 0 || y >= self.height.max(1) {
            return None;
        }
        if let Some(title) = &self.title {
            if x >= title.left && x < title.left + title.width.max(0) {
                return Some(CaptionTextPart::Filename);
            }
        }
        if let Some(detail) = &self.detail {
            if x >= detail.left && x < detail.left + detail.width.max(0) {
                return Some(CaptionTextPart::Detail);
            }
        }
        if let Some(separator) = &self.separator {
            if x >= separator.left && x < separator.left + separator.width.max(0) {
                return Some(CaptionTextPart::Detail);
            }
        }
        None
    }

    /// Which part of the written line a point asks a tooltip for, or `None`.
    /// CONTRACT: detail run -> `Detail`; name run -> `Filename` only when `!detail_complete`
    /// (facts cut or omitted); when both title and detail runs are absent and `line_present`, any
    /// point in `0..name_right` x `0..height.max(1)` answers `Filename` (caption narrowed past its
    /// name). Caller: `src/ui/preview_window/pin_chrome_layout.rs::caption_text_tooltip_target`.
    pub(crate) fn tooltip_part_at(&self, x: i32, y: i32) -> Option<CaptionTextPart> {
        if let Some(part) = self.part_at(x, y) {
            return match part {
                CaptionTextPart::Detail if self.detail.is_some() => Some(CaptionTextPart::Detail),
                CaptionTextPart::Filename if !self.detail_complete => {
                    Some(CaptionTextPart::Filename)
                }
                _ => None,
            };
        }
        if self.line_present
            && self.title.is_none()
            && self.detail.is_none()
            && y >= 0
            && y < self.height.max(1)
            && x >= 0
            && x < self.name_right.max(0)
        {
            return Some(CaptionTextPart::Filename);
        }
        None
    }

    /// Tooltip anchor box for `part`: whole caption row (`0..height.max(1)`) at the run's columns
    /// (`run.left .. run.left + run.width.max(1)`); `Detail` falls back to the separator run. A
    /// caption narrowed past its name anchors `0..name_right` for `Filename` when runs are absent,
    /// `line_present` and `name_right > 0`. Caller: `src/ui/preview_window/paint.rs::paint_pin_tooltip`.
    pub(crate) fn run_anchor(&self, part: CaptionTextPart) -> Option<RECT> {
        if let Some(run) = match part {
            CaptionTextPart::Filename => self.title.as_ref(),
            CaptionTextPart::Detail => self.detail.as_ref().or(self.separator.as_ref()),
        } {
            return Some(RECT {
                left: run.left,
                top: 0,
                right: run.left + run.width.max(1),
                bottom: self.height.max(1),
            });
        }
        (part == CaptionTextPart::Filename
            && self.line_present
            && self.title.is_none()
            && self.detail.is_none()
            && self.name_right > 0)
            .then(|| RECT {
                left: 0,
                top: 0,
                right: self.name_right,
                bottom: self.height.max(1),
            })
    }
}

/// Cache key for `caption_text_layout`: every input its arithmetic reads. `pill_width` is the
/// language-dependent pill width for `dpi` (measured from the current `pin.page.read_only` words),
/// so a language change invalidates the layout even when `read_only` is unchanged.
#[derive(PartialEq, Eq)]
struct CaptionTextLayoutKey {
    width: i32,
    height: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
    read_only: bool,
    pill_width: i32,
    loading: bool,
    title: String,
    detail: String,
}

thread_local! {
    /// Single-entry thread-local cache of the last `caption_text_layout` result. Both the paint and
    /// the pointer/tooltip roads (`src/ui/preview_window/pin_input.rs::pinned_caption_text_layout`)
    /// call `caption_text_layout`; caching avoids GDI measurement per pointer move. One entry is
    /// enough for the one pin in hand per thread. Cleared by `release_caption_surface` with
    /// `CAPTION_STRIP`.
    static CAPTION_TEXT_LAYOUT: RefCell<Option<(CaptionTextLayoutKey, CaptionTextLayout)>> =
        const { RefCell::new(None) };
}

/// Lay out a caption's written line (pill, name, separator, facts) for a strip `width x height`
/// at `dpi`; returns the cached layout when `CaptionTextLayoutKey` matches, else measures through
/// `GdiTextMeasurer` via `caption_text_layout_with` and stores it in `CAPTION_TEXT_LAYOUT`.
///
/// PILL: drawn only when `read_only && title_fits_beside_pill(...)`; `READ_ONLY_PILL_PIXELS` tall,
/// vertically centered, `src/text/pin_chrome/page_marks.rs::read_only_pill_width_cached` wide,
/// right edge at `title_right - gap`
/// (`READ_ONLY_PILL_GAP_PIXELS`), clamped into the strip. `name_right` = pill.left if present,
/// else `title_right` (leftmost button's `rect.left`, or `width` when no buttons fit).
///
/// FITTING: name first. No runs when `!name_fits || right <= left || title.is_empty()`
/// (`detail_complete = detail.is_empty()`). If the full title measures wider than `available`
/// (`right - left`), it is cut with `fit_text_with` and facts are omitted for the tooltip.
/// Otherwise title whole; empty detail -> name only, `detail_complete = true`. With detail,
/// `detail_left = left + title_width + separator_width` and `remaining = right - detail_left`;
/// `remaining <= 0` or empty fitted detail -> no separator/detail, `detail_complete = false`; else
/// whole detail if it fits, else cut with `fit_text_with` (`detail_complete = whole`).
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::caption_text_tooltip_target`,
/// `src/ui/preview_window/paint.rs::paint_pin_tooltip`.
#[allow(clippy::too_many_arguments)] // The strip's box, scale, buttons, pill and two runs are one question.
pub(crate) fn caption_text_layout(
    width: i32,
    height: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
    read_only: bool,
    loading: bool,
    title: &str,
    detail: &str,
) -> CaptionTextLayout {
    let key = CaptionTextLayoutKey {
        width,
        height,
        dpi,
        maximizable,
        full_mode_offered,
        read_only,
        pill_width: if read_only {
            super::page_marks::read_only_pill_width_cached(DpiScale::from_dpi(dpi))
        } else {
            0
        },
        loading,
        title: title.to_string(),
        detail: detail.to_string(),
    };
    let cached = CAPTION_TEXT_LAYOUT.with(|cell| {
        let cell = cell.borrow();
        cell.as_ref()
            .filter(|(held, _)| *held == key)
            .map(|(_, layout)| layout.clone())
    });
    if let Some(layout) = cached {
        return layout;
    }

    let layout = caption_text_layout_with(
        &GdiTextMeasurer,
        width,
        height,
        dpi,
        maximizable,
        full_mode_offered,
        read_only,
        loading,
        title,
        detail,
    );
    CAPTION_TEXT_LAYOUT.with(|cell| {
        *cell.borrow_mut() = Some((key, layout.clone()));
    });
    layout
}

/// Uncached `caption_text_layout` core measuring through `measurer` (`caption_text_layout` passes
/// `GdiTextMeasurer`). `loading` only toggles the `spinner_inset` shift of `left`.
#[allow(clippy::too_many_arguments)] // The strip's box, scale, buttons, pill and two runs are one question.
fn caption_text_layout_with(
    measurer: &impl TextMeasurer,
    width: i32,
    height: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
    read_only: bool,
    loading: bool,
    title: &str,
    detail: &str,
) -> CaptionTextLayout {
    let dpi_scale = DpiScale::from_dpi(dpi);
    let scale = dpi_scale.factor();
    let mut layout = CaptionTextLayout {
        height,
        line_present: !title.is_empty() || !detail.is_empty(),
        ..CaptionTextLayout::default()
    };

    let buttons = button_boxes(width, height, dpi, maximizable, full_mode_offered);
    let title_right = buttons
        .iter()
        .map(|button| button.rect.left)
        .min()
        .unwrap_or(width);

    let pill = if read_only && title_fits_beside_pill(width, dpi, maximizable, full_mode_offered) {
        let pill_height =
            text_paint::scaled(super::page_marks::READ_ONLY_PILL_PIXELS as i32, scale);
        let gap = text_paint::scaled(super::page_marks::READ_ONLY_PILL_GAP_PIXELS as i32, scale);
        let right = title_right - gap;
        let left = right - super::page_marks::read_only_pill_width_cached(dpi_scale);
        let top = ((height - pill_height) / 2).max(0);
        let box_ = RECT {
            left: left.max(0),
            top,
            right: right.min(width),
            bottom: (top + pill_height).min(height),
        };
        (box_.right - box_.left > 0).then_some(box_)
    } else {
        None
    };
    layout.pill = pill;

    let name_right = pill.map(|box_| box_.left).unwrap_or(title_right);
    layout.name_right = name_right;
    let name_fits = if pill.is_some() {
        title_fits_beside_pill(width, dpi, maximizable, full_mode_offered)
    } else {
        title_fits(width, dpi, maximizable, full_mode_offered)
    };

    let padding = text_paint::scaled(TITLE_PADDING_PIXELS as i32, scale);
    let left = padding + spinner_inset(loading.then_some(0.0), scale);
    let right = name_right - padding;
    layout.left = left;
    layout.right = right;

    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );
    layout.cell = cell;
    layout.top = ((height - cell) / 2).max(0);

    if !name_fits || right <= left || title.is_empty() {
        layout.detail_complete = detail.is_empty();
        return layout;
    }

    let style = caption_style([0, 0, 0]);
    let available = right - left;
    let full_title_width = measurer.measure_width(&style, title, dpi_scale);
    if full_title_width > available {
        let fitted = fit_text_with(measurer, dpi_scale, &style, title, available);
        if fitted.is_empty() {
            layout.detail_complete = detail.is_empty();
            return layout;
        }
        let fitted_width = measurer.measure_width(&style, &fitted, dpi_scale);
        layout.title = Some(CaptionTextRun {
            text: fitted,
            left,
            width: fitted_width,
        });
        layout.detail_complete = detail.is_empty();
        return layout;
    }

    layout.title = Some(CaptionTextRun {
        text: title.to_string(),
        left,
        width: full_title_width,
    });
    if detail.is_empty() {
        layout.detail_complete = true;
        return layout;
    }

    let separator_width = measurer.measure_width(&style, TITLE_DETAIL_SEPARATOR, dpi_scale);
    let separator_left = left + full_title_width;
    let detail_left = separator_left + separator_width;
    let remaining = right - detail_left;
    if remaining <= 0 {
        layout.detail_complete = false;
        return layout;
    }

    let full_detail_width = measurer.measure_width(&style, detail, dpi_scale);
    let (fitted_detail, fitted_width, whole) = if full_detail_width <= remaining {
        (detail.to_string(), full_detail_width, true)
    } else {
        let fitted = fit_text_with(measurer, dpi_scale, &style, detail, remaining);
        if fitted.is_empty() {
            layout.detail_complete = false;
            return layout;
        }
        let fitted_width = measurer.measure_width(&style, &fitted, dpi_scale);
        (fitted, fitted_width, false)
    };

    layout.separator = Some(CaptionTextRun {
        text: TITLE_DETAIL_SEPARATOR.to_string(),
        left: separator_left,
        width: separator_width,
    });
    layout.detail = Some(CaptionTextRun {
        text: fitted_detail,
        left: detail_left,
        width: fitted_width,
    });
    layout.detail_complete = whole;
    layout
}

/// Tooltip wording for `part`: `Detail` -> `detail` verbatim; `Filename` -> `title` + separator +
/// `detail` (whole caption line), degrading to `title` when detail empty, `detail` when title
/// empty, `""` when both empty.
pub(crate) fn caption_tooltip_text(part: CaptionTextPart, title: &str, detail: &str) -> String {
    match part {
        CaptionTextPart::Detail => detail.to_string(),
        CaptionTextPart::Filename => match (title.is_empty(), detail.is_empty()) {
            (true, _) => detail.to_string(),
            (false, true) => title.to_string(),
            (false, false) => format!("{title}{TITLE_DETAIL_SEPARATOR}{detail}"),
        },
    }
}

/// Fit `text` into `available` px through `measurer`/`dpi`: `text` unchanged when it fits, `""`
/// when `available <= 0`, else longest prefix + `…` via `longest_prefix_that_fits` (`""` when
/// nothing fits beside the ellipsis).
fn fit_text_with(
    measurer: &impl TextMeasurer,
    dpi: DpiScale,
    style: &text_paint::TextStyle,
    text: &str,
    available: i32,
) -> String {
    if available <= 0 {
        return String::new();
    }
    let full = measurer.measure_width(style, text, dpi);
    if full <= available {
        return text.to_string();
    }
    let ellipsis = measurer.measure_width(style, "…", dpi);
    let budget = (available - ellipsis).max(0);
    longest_prefix_that_fits(text, budget, &mut |prefix| {
        measurer.measure_width(style, prefix, dpi)
    })
}

/// Natural width in px for a hover bar to show `title` + separator + `detail` whole at `dpi`:
/// `measure(title) + measure(" · " + detail if non-empty) + 2 * padding`, floored to `max(1)`;
/// `(padding * 2).max(1)` when `title` is empty (detail ignored without a title). Sizes the
/// vertical single-line Info Panel (`src/ui/preview_window/hover_chrome.rs::cached_single_line_width`).
pub(crate) fn hover_bar_natural_width(title: &str, detail: &str, dpi: u32) -> i32 {
    let dpi_scale = DpiScale::from_dpi(dpi);
    let scale = dpi_scale.factor();
    let padding = text_paint::scaled(TITLE_PADDING_PIXELS as i32, scale);
    if title.is_empty() {
        return (padding * 2).max(1);
    }
    let measurer = &GdiTextMeasurer;
    let style = caption_style([0, 0, 0]);
    let title_width = measurer.measure_width(&style, title, dpi_scale);
    let detail_width = if detail.is_empty() {
        0
    } else {
        measurer.measure_width(&style, TITLE_DETAIL_SEPARATOR, dpi_scale)
            + measurer.measure_width(&style, detail, dpi_scale)
    };
    (title_width + detail_width + padding * 2).max(1)
}

/// Lay out a hover bar's written line (title, separator, detail) over the full padded width with
/// the same `TITLE_DETAIL_SEPARATOR` and `fit_text_with` fitting as `caption_text_layout_with`,
/// but no buttons, read-only pill, or loading arc. Used by `paint_hover_bar` and
/// `src/text/pin_chrome/info_panel.rs::single_line_info_panel_text_lines`.
pub(super) fn hover_bar_text_layout(
    width: i32,
    height: i32,
    dpi: u32,
    title: &str,
    detail: &str,
) -> CaptionTextLayout {
    let measurer = &GdiTextMeasurer;
    let dpi_scale = DpiScale::from_dpi(dpi);
    let scale = dpi_scale.factor();
    let mut layout = CaptionTextLayout {
        height,
        line_present: !title.is_empty() || !detail.is_empty(),
        ..CaptionTextLayout::default()
    };

    let padding = text_paint::scaled(TITLE_PADDING_PIXELS as i32, scale);
    let left = padding;
    let right = width - padding;
    layout.left = left;
    layout.right = right;
    layout.name_right = right;

    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );
    layout.cell = cell;
    layout.top = ((height - cell) / 2).max(0);

    if right <= left || title.is_empty() {
        layout.detail_complete = detail.is_empty();
        return layout;
    }

    let style = caption_style([0, 0, 0]);
    let available = right - left;
    let full_title_width = measurer.measure_width(&style, title, dpi_scale);
    if full_title_width > available {
        let fitted = fit_text_with(measurer, dpi_scale, &style, title, available);
        if fitted.is_empty() {
            layout.detail_complete = detail.is_empty();
            return layout;
        }
        let fitted_width = measurer.measure_width(&style, &fitted, dpi_scale);
        layout.title = Some(CaptionTextRun {
            text: fitted,
            left,
            width: fitted_width,
        });
        layout.detail_complete = detail.is_empty();
        return layout;
    }

    layout.title = Some(CaptionTextRun {
        text: title.to_string(),
        left,
        width: full_title_width,
    });
    if detail.is_empty() {
        layout.detail_complete = true;
        return layout;
    }

    let separator_width = measurer.measure_width(&style, TITLE_DETAIL_SEPARATOR, dpi_scale);
    let separator_left = left + full_title_width;
    let detail_left = separator_left + separator_width;
    let remaining = right - detail_left;
    if remaining <= 0 {
        layout.detail_complete = false;
        return layout;
    }

    let full_detail_width = measurer.measure_width(&style, detail, dpi_scale);
    let (fitted_detail, fitted_width, whole) = if full_detail_width <= remaining {
        (detail.to_string(), full_detail_width, true)
    } else {
        let fitted = fit_text_with(measurer, dpi_scale, &style, detail, remaining);
        if fitted.is_empty() {
            layout.detail_complete = false;
            return layout;
        }
        let fitted_width = measurer.measure_width(&style, &fitted, dpi_scale);
        (fitted, fitted_width, false)
    };

    layout.separator = Some(CaptionTextRun {
        text: TITLE_DETAIL_SEPARATOR.to_string(),
        left: separator_left,
        width: separator_width,
    });
    layout.detail = Some(CaptionTextRun {
        text: fitted_detail,
        left: detail_left,
        width: fitted_width,
    });
    layout.detail_complete = whole;
    layout
}

/// Paint a hover chrome bar: background, bottom hairline (`palette.hover(0.18)`), and the written
/// line via `hover_bar_text_layout` + `paint_title_in(DetailInk::Plain)`; no command buttons.
/// `opacity` 0..=255: all four BGRA channels are sealed to 255 first, then scaled premultiplied
/// with rounding (`(c * opacity + 127) / 255`), so the whole bar (text included) fades over the
/// preview below. `ChromeBarTransparent` passes `((100 - transparency) * 255 + 50) / 100` for
/// `hover_chrome_transparency` (`src/ui/preview_window/hover_chrome.rs`); `255` is the opaque bar.
pub(crate) fn paint_hover_chrome(
    surface: &DibSurface,
    palette: &ChromePalette,
    title: &str,
    detail: &str,
    dpi: u32,
    opacity: u8,
) {
    paint_hover_bar(
        surface,
        palette,
        title,
        detail,
        dpi,
        opacity,
        DetailInk::Plain,
    );
}

/// Paint a single-line Info Panel: `paint_hover_bar` at opacity 255 with `DetailInk::Captioned`,
/// so each fact's caption name and value take `palette.info_caption_ink()` / `info_value_ink()`.
pub(crate) fn paint_hover_info_panel(
    surface: &DibSurface,
    palette: &ChromePalette,
    title: &str,
    detail: &str,
    dpi: u32,
) {
    paint_hover_bar(
        surface,
        palette,
        title,
        detail,
        dpi,
        255,
        DetailInk::Captioned,
    );
}

/// Whether the facts after a name are bare values (`palette.number`) or captioned facts whose
/// caption names and values have inks of their own.
#[derive(Clone, Copy, PartialEq, Eq)]
enum DetailInk {
    /// A pin caption's or a bare chrome bar's facts, in the theme's numbers' ink.
    Plain,
    /// An info panel's captioned facts: each caption name in the caption ink and its value in
    /// the values' ink (see `ChromePalette::info_caption_ink` and `info_value_ink`).
    Captioned,
}

/// Shared paint body for `paint_hover_chrome`/`paint_hover_info_panel`: background, bottom hairline
/// (`palette.hover(0.18)`), text via `hover_bar_text_layout` + `paint_title_in`, seal alpha to 255,
/// then scale all channels by `opacity` (premultiplied).
fn paint_hover_bar(
    surface: &DibSurface,
    palette: &ChromePalette,
    title: &str,
    detail: &str,
    dpi: u32,
    opacity: u8,
    detail_ink: DetailInk,
) {
    let length = surface.width as usize * surface.height as usize * 4;
    let width = surface.width as i32;
    let height = surface.height as i32;
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();

    text_paint::fill_rect(
        surface,
        RECT {
            left: 0,
            top: 0,
            right: width,
            bottom: height,
        },
        palette.background,
    );

    let hairline = palette.hover(0.18);
    text_paint::fill_rect(
        surface,
        RECT {
            left: 0,
            top: height - 1,
            right: width,
            bottom: height,
        },
        hairline,
    );

    let layout = hover_bar_text_layout(width, height, dpi, title, detail);
    paint_title_in(surface, palette, &layout, scale, detail_ink);

    let pixels = unsafe { std::slice::from_raw_parts_mut(surface_pixels(surface), length) };
    for pixel in pixels.as_chunks_mut::<4>().0 {
        pixel[3] = 255;
    }
    if opacity < 255 {
        for pixel in pixels.as_chunks_mut::<4>().0 {
            for channel in pixel.iter_mut() {
                *channel = (((*channel as u32 * opacity as u32) + 127) / 255) as u8;
            }
        }
    }
}

/// Paint a caption strip into `surface`: background, bottom hairline (`palette.hover(0.18)`), every
/// box from `button_boxes`, Read-only pill, loading arc, and the written line from
/// `caption_text_layout`; then seal alpha to 255 and cache the sealed bytes in `CAPTION_STRIP`.
///
/// Cache: reuses `CAPTION_STRIP` when `CaptionStrip::painted_from` matches (surface size, `dpi`,
/// palette `background`/`foreground`/`accent`/`number`/`dark`, and every `Caption` field).
pub(crate) fn paint_caption(
    surface: &DibSurface,
    palette: &ChromePalette,
    caption: &Caption,
    dpi: u32,
) {
    let length = surface.width as usize * surface.height as usize * 4;

    // Cache reuse: pinned windows repaint at frame rate for the playhead on the bar, not this
    // strip; redrawing the title would cost a font create/delete, `GetTextExtentPoint32W` calls
    // and a glyph walk for identical bytes. `CaptionStrip::painted_from` compares every paint
    // input; dropping one (e.g. hovered/pressed) leaves a stale wash under the pointer.
    let reused = CAPTION_STRIP.with(|cell| {
        let cached = cell.borrow();
        let Some(strip) = cached.as_ref() else {
            return false;
        };
        if strip.pixels.len() != length || !strip.painted_from(surface, palette, caption, dpi) {
            return false;
        }

        unsafe {
            std::slice::from_raw_parts_mut(surface_pixels(surface), length)
                .copy_from_slice(&strip.pixels);
        }
        true
    });
    if reused {
        return;
    }

    let width = surface.width as i32;
    let height = surface.height as i32;
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let full_mode_offered = caption.full_mode.is_some();

    text_paint::fill_rect(
        surface,
        RECT {
            left: 0,
            top: 0,
            right: width,
            bottom: height,
        },
        palette.background,
    );

    // Bottom hairline (`palette.hover(0.18)`) separates the strip from a picture of any color.
    let hairline = palette.hover(0.18);
    text_paint::fill_rect(
        surface,
        RECT {
            left: 0,
            top: height - 1,
            right: width,
            bottom: height,
        },
        hairline,
    );

    let buttons = button_boxes(width, height, dpi, caption.maximizable, full_mode_offered);
    for button in &buttons {
        paint_button(surface, palette, caption, *button, scale);
    }

    // One layout for pill + written line (`caption_text_layout`): pill is drawn first at its box
    // and the title's room stops left of it when present. A caption too narrow for pill + name
    // keeps the name and drops the pill (decided inside the layout).
    let layout = caption_text_layout(
        width,
        height,
        dpi,
        caption.maximizable,
        full_mode_offered,
        caption.read_only,
        caption.loading.is_some(),
        caption.title,
        caption.detail,
    );
    if let Some(box_) = layout.pill {
        super::page_marks::paint_read_only_pill(surface, palette, box_, dpi);
    }
    // Loading arc at the left of the name, drawn before the title; the written line's `left` is
    // shifted by `spinner_inset` while `loading` is `Some`. Drawn in the caption because a Full
    // Mode viewer covers the band's own arc.
    if let Some(angle) = caption.loading {
        paint_loading_arc(surface, palette, angle, scale);
    }
    paint_title(surface, palette, &layout, scale);

    // Tooltip is not painted here: `src/ui/preview_window/paint.rs::paint_pin_tooltip` places its
    // own panel below the strip over the media (see `caption_tooltip_text` for wording).
    //
    // GOTCHA: GDI writes color but leaves alpha at 0; `AC_SRC_ALPHA` compositing would make every
    // glyph and run box a hole. Seal alpha to 255 once after the last GDI call (not per run, or a
    // later fill resets it to 0).
    let pixels = unsafe { std::slice::from_raw_parts_mut(surface_pixels(surface), length) };
    for pixel in pixels.as_chunks_mut::<4>().0 {
        pixel[3] = 255;
    }

    // Cache the sealed bytes (post-seal) so the next identical paint copies the exact final
    // pixels; pre-seal pixels would lack the alpha coverage.
    let painted = pixels.to_vec();
    CAPTION_STRIP.with(|cell| {
        *cell.borrow_mut() = Some(CaptionStrip {
            width: surface.width,
            height: surface.height,
            dpi,
            title: caption.title.to_string(),
            detail: caption.detail.to_string(),
            maximized: caption.maximized,
            read_only: caption.read_only,
            maximizable: caption.maximizable,
            detachable: caption.detachable,
            always_on_top: caption.always_on_top,
            full_mode: caption.full_mode,
            hovered: caption.hovered,
            pressed: caption.pressed,
            loading: caption.loading,
            background: palette.background,
            foreground: palette.foreground,
            accent: palette.accent,
            number: palette.number,
            dark: palette.dark,
            pixels: painted,
        });
    });
}

// Single-entry thread-local cache of the last painted strip plus every input it was drawn from.
// Per-thread: preview paints run on the preview thread into a thread-owned surface; a cache shared
// across windows would hand one window another's pixels.
thread_local! {
    static CAPTION_STRIP: RefCell<Option<CaptionStrip>> = const { RefCell::new(None) };
}

/// Drop this thread's `CAPTION_STRIP` and `CAPTION_TEXT_LAYOUT` caches when idle (called by
/// `src/ui/preview_window.rs::release_idle_surfaces`); the next caption paint rebuilds them.
pub(crate) fn release_caption_surface() {
    CAPTION_STRIP.with(|cell| {
        if let Ok(mut strip) = cell.try_borrow_mut() {
            *strip = None;
        }
    });
    CAPTION_TEXT_LAYOUT.with(|cell| {
        if let Ok(mut layout) = cell.try_borrow_mut() {
            *layout = None;
        }
    });
}

/// Cached caption strip: every input it was painted from plus the sealed BGRA output.
struct CaptionStrip {
    width: u32,
    height: u32,
    dpi: u32,
    title: String,
    detail: String,
    maximized: bool,
    read_only: bool,
    maximizable: bool,
    detachable: bool,
    always_on_top: bool,
    full_mode: Option<bool>,
    hovered: Option<CaptionButton>,
    pressed: Option<CaptionButton>,
    loading: Option<f32>,
    background: [u8; 3],
    foreground: [u8; 3],
    accent: [u8; 3],
    number: [u8; 3],
    dark: bool,
    /// Sealed BGRA bytes (`width * height * 4`); copied verbatim on a cache hit.
    pixels: Vec<u8>,
}

impl CaptionStrip {
    /// Whether this strip was painted from the same inputs: surface size, `dpi`, every `Caption`
    /// field and the palette fields `paint_caption` reads (background, foreground, accent, number,
    /// dark; `blue`/`caption`/`value` are not read by the caption). A missed input redraws rather
    /// than copies stale pixels.
    ///
    /// WHY each is in the key: Close wash is fixed red `[196,43,28]`/`[178,32,32]` (theme-free);
    /// every other wash is `palette.hover()` = background blended toward white/black by `dark`;
    /// AlwaysOnTop/Detach/FullMode ink is `palette.number`; `hovered`/`pressed` change the wash.
    fn painted_from(
        &self,
        surface: &DibSurface,
        palette: &ChromePalette,
        caption: &Caption,
        dpi: u32,
    ) -> bool {
        self.width == surface.width
            && self.height == surface.height
            && self.dpi == dpi
            && self.title == caption.title
            && self.detail == caption.detail
            && self.maximized == caption.maximized
            && self.read_only == caption.read_only
            && self.maximizable == caption.maximizable
            && self.detachable == caption.detachable
            && self.always_on_top == caption.always_on_top
            && self.full_mode == caption.full_mode
            && self.hovered == caption.hovered
            && self.pressed == caption.pressed
            && self.loading == caption.loading
            && self.background == palette.background
            && self.foreground == palette.foreground
            && self.accent == palette.accent
            && self.number == palette.number
            && self.dark == palette.dark
    }
}

/// Paint one button's wash and glyph into `surface` (`button.rect` in caption-local px).
/// CONTRACT: `Detach` is offered only when `caption.detachable`, `FullMode` only when
/// `caption.full_mode.is_some()`; an unoffered button ignores hover/press. State buttons
/// (`AlwaysOnTop` on, `Detach` when `!detachable`, `FullMode` when `Some(true)`) always get a
/// `palette.hover` wash (0.10 rest / 0.15 hover / 0.18 press) and `palette.number` ink; others
/// wash only on hover (0.10) / press (0.18), Close in fixed Windows red, and use
/// `palette.foreground` / `palette.faded()` / white-cross ink as coded below.
fn paint_button(
    surface: &DibSurface,
    palette: &ChromePalette,
    caption: &Caption,
    button: CaptionButtonBox,
    scale: f32,
) {
    // Unoffered = detached window's Detach (spent state, ink says so) or a `FullMode` with no
    // `full_mode` (no box exists anyway: `caption_button_kinds`). A detached window keeps its
    // Detach box in place and FullMode stays live there (its process can repin).
    let offered = (caption.detachable || button.kind != CaptionButton::Detach)
        && (caption.full_mode.is_some() || button.kind != CaptionButton::FullMode);
    let pressed = offered && caption.pressed == Some(button.kind);
    let hovered = offered && caption.hovered == Some(button.kind);

    // State-telling buttons always wash; `wearing_state` is the exact predicate. Detach's press
    // is never armed (`src/ui/preview_window/pin_input.rs::caption_button_at` returns `None`);
    // `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window` also returns early.
    let wearing_state = match button.kind {
        CaptionButton::AlwaysOnTop => caption.always_on_top,
        CaptionButton::Detach => !caption.detachable,
        CaptionButton::FullMode => caption.full_mode == Some(true),
        _ => false,
    };

    if wearing_state {
        let wash = if pressed {
            palette.hover(0.18)
        } else if hovered {
            palette.hover(0.15)
        } else {
            palette.hover(0.10)
        };
        text_paint::fill_rect(surface, button.rect, wash);
    } else if pressed || hovered {
        // Close uses Windows' fixed reds ([196,43,28] hover, [178,32,32] pressed), theme-free; every
        // other button washes with `palette.hover(...)` (background toward white/black by `dark`).
        let wash = if button.kind == CaptionButton::Close {
            if pressed {
                [178, 32, 32]
            } else {
                [196, 43, 28]
            }
        } else if pressed {
            palette.hover(0.18)
        } else {
            palette.hover(0.10)
        };

        text_paint::fill_rect(surface, button.rect, wash);
    }

    // Ink exceptions in order: hovered/pressed Close cross is white; state buttons use
    // `palette.number` (lit when hovered/pressed); unoffered buttons, off AlwaysOnTop and
    // non-full FullMode (when not hovered/pressed) use `palette.faded()`; else `foreground`.
    let ink = if button.kind == CaptionButton::Close && (pressed || hovered) {
        [255, 255, 255]
    } else if wearing_state {
        match pressed || hovered {
            true => palette.lit(palette.number),
            false => palette.number,
        }
    } else if !offered
        || (button.kind == CaptionButton::AlwaysOnTop
            && !caption.always_on_top
            && !pressed
            && !hovered)
        || (button.kind == CaptionButton::FullMode
            && caption.full_mode != Some(true)
            && !pressed
            && !hovered)
    {
        palette.faded()
    } else {
        palette.foreground
    };

    paint_glyph(surface, button, caption.maximized, ink, scale);
}

/// Draw `button.kind`'s glyph centred in `button.rect`: glyph span `GLYPH_PIXELS` scaled (min 6
/// px), stroke `GLYPH_STROKE_PIXELS` scaled (min 1 px). `Maximize` draws the restore pair when
/// `maximized`; `buffer` is the surface's full BGRA slice, `width` its pixel stride.
pub(super) fn paint_glyph(
    surface: &DibSurface,
    button: CaptionButtonBox,
    maximized: bool,
    ink: [u8; 3],
    scale: f32,
) {
    let buffer = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };
    let width = surface.width as i32;

    let center_x = (button.rect.left + button.rect.right) / 2;
    let center_y = (button.rect.top + button.rect.bottom) / 2;
    let glyph = text_paint::scaled(GLYPH_PIXELS as i32, scale).max(6);
    let stroke = (GLYPH_STROKE_PIXELS * scale).max(1.0);
    let half = glyph / 2;

    match button.kind {
        CaptionButton::Previous => {
            draw_chevron(buffer, width, center_x, center_y, glyph, stroke, ink, false)
        }
        CaptionButton::Next => {
            draw_chevron(buffer, width, center_x, center_y, glyph, stroke, ink, true)
        }
        CaptionButton::FullMode => lucide::draw(
            buffer,
            width,
            LucideIcon::FileText,
            center_x,
            center_y,
            glyph,
            stroke,
            ink,
        ),
        CaptionButton::OpenWith => lucide::draw(
            buffer,
            width,
            LucideIcon::ExternalLink,
            center_x,
            center_y,
            glyph,
            stroke,
            ink,
        ),
        CaptionButton::OpenWithList => {
            draw_open_with_list(buffer, width, center_x, center_y, glyph, stroke, ink)
        }
        CaptionButton::AlwaysOnTop => {
            draw_pin_top(buffer, width, center_x, center_y, glyph, stroke, ink)
        }
        CaptionButton::Detach => {
            draw_detached_window(buffer, width, center_x, center_y, glyph, stroke, ink)
        }
        CaptionButton::Minimize => {
            let top = center_y;
            fill_box(
                buffer,
                width,
                RECT {
                    left: center_x - half,
                    top,
                    right: center_x + half + 1,
                    bottom: top + stroke.round().max(1.0) as i32,
                },
                ink,
                1.0,
            );
        }
        // Restore glyph when `maximized`: back window box then front window box, offset by `inset`
        // (3 logical px scaled, min 1) like Windows' restore icon.
        CaptionButton::Maximize if maximized => {
            let inset = text_paint::scaled(3, scale).max(1);
            stroke_box(
                buffer,
                width,
                RECT {
                    left: center_x - half + inset,
                    top: center_y - half,
                    right: center_x + half + 1,
                    bottom: center_y + half + 1 - inset,
                },
                stroke,
                ink,
                1.0,
            );
            stroke_box(
                buffer,
                width,
                RECT {
                    left: center_x - half,
                    top: center_y - half + inset,
                    right: center_x + half + 1 - inset,
                    bottom: center_y + half + 1,
                },
                stroke,
                ink,
                1.0,
            );
        }
        CaptionButton::Maximize => {
            stroke_box(
                buffer,
                width,
                RECT {
                    left: center_x - half,
                    top: center_y - half,
                    right: center_x + half + 1,
                    bottom: center_y + half + 1,
                },
                stroke,
                ink,
                1.0,
            );
        }
        CaptionButton::Close => draw_cross(buffer, width, center_x, center_y, glyph, stroke, ink),
    }
}

/// Draw a caption strip's written line in `DetailInk::Plain` (called only by `paint_caption`).
fn paint_title(
    surface: &DibSurface,
    palette: &ChromePalette,
    layout: &CaptionTextLayout,
    scale: f32,
) {
    paint_title_in(surface, palette, layout, scale, DetailInk::Plain);
}

/// Draw `layout`'s title, separator and detail runs via `text_paint::RunPainter`: title in
/// `palette.foreground`; value ink is `palette.number` (`Plain`) or `palette.info_value_ink()`
/// (`Captioned`). `Captioned` splits `detail.text` on `TITLE_DETAIL_SEPARATOR` and draws each
/// segment through `src/text/pin_chrome/info_panel.rs::paint_captioned_fact`; skipped when
/// `right <= left` or both runs absent.
fn paint_title_in(
    surface: &DibSurface,
    palette: &ChromePalette,
    layout: &CaptionTextLayout,
    scale: f32,
    detail_ink: DetailInk,
) {
    if layout.right <= layout.left || (layout.title.is_none() && layout.detail.is_none()) {
        return;
    }

    let style = caption_style(palette.foreground);
    let value_ink = match detail_ink {
        DetailInk::Plain => palette.number,
        DetailInk::Captioned => palette.info_value_ink(),
    };
    let detail_style = caption_style(value_ink);
    let rect = RECT {
        left: layout.left,
        top: layout.top,
        right: layout.right,
        bottom: (layout.top + layout.cell).min(surface.height as i32),
    };
    let mut painter = text_paint::RunPainter::new(surface, scale);

    if let Some(title) = &layout.title {
        painter.draw(
            &title.text,
            title.left + 1,
            rect,
            &style,
            palette.foreground,
            palette.background,
        );
    }
    if let Some(separator) = &layout.separator {
        painter.draw(
            &separator.text,
            separator.left + 1,
            RECT {
                left: separator.left,
                right: layout.right,
                ..rect
            },
            &detail_style,
            value_ink,
            palette.background,
        );
    }
    if let Some(detail) = &layout.detail {
        let detail_rect = RECT {
            left: detail.left,
            right: layout.right,
            ..rect
        };
        match detail_ink {
            DetailInk::Plain => painter.draw(
                &detail.text,
                detail.left + 1,
                detail_rect,
                &detail_style,
                value_ink,
                palette.background,
            ),
            DetailInk::Captioned => {
                let measurer = &GdiTextMeasurer;
                let dpi_scale = DpiScale::from_factor(scale);
                let mut x = detail.left;
                for (index, segment) in detail.text.split(TITLE_DETAIL_SEPARATOR).enumerate() {
                    if index > 0 {
                        let width = measurer.measure_width(
                            &detail_style,
                            TITLE_DETAIL_SEPARATOR,
                            dpi_scale,
                        );
                        painter.draw(
                            TITLE_DETAIL_SEPARATOR,
                            x + 1,
                            RECT {
                                left: x,
                                right: layout.right,
                                ..rect
                            },
                            &detail_style,
                            value_ink,
                            palette.background,
                        );
                        x += width;
                    }
                    x = paint_captioned_fact(
                        &mut painter,
                        measurer,
                        palette,
                        &detail_style,
                        dpi_scale,
                        segment,
                        x,
                        RECT {
                            left: x,
                            right: layout.right,
                            ..rect
                        },
                    );
                }
            }
        }
    }
}

/// Longest prefix of `title` that fits `budget` px, plus a trailing `…`.
///
/// Binary search over char-boundary prefixes (`title.char_indices().skip(1)` => prefix lengths
/// 1..len-1 chars): O(log n) `width` calls assuming `width` is non-decreasing in prefix length,
/// vs one measurement per char when walked. `width` is injected (no GDI) so tests pin the
/// arithmetic; callers in this file: `fit_text_with` and `fit_title`.
///
/// CONTRACT: `""` when no prefix fits beside the ellipsis (never a bare `…`); the full title is
/// never returned here (callers early-return it when it fits); a single-char title has no
/// boundary and yields `""`.
pub(super) fn longest_prefix_that_fits(
    title: &str,
    budget: i32,
    width: &mut dyn FnMut(&str) -> i32,
) -> String {
    let boundaries: Vec<usize> = title
        .char_indices()
        .skip(1)
        .map(|(index, _)| index)
        .collect();

    // `low` ends as the count of boundaries whose prefix fits (binary search on monotone width).
    let mut low = 0usize;
    let mut high = boundaries.len();
    while low < high {
        let middle = low + (high - low) / 2;
        if width(&title[..boundaries[middle]]) <= budget {
            low = middle + 1;
        } else {
            high = middle;
        }
    }

    // `low - 1` is the last fitting boundary (byte index of the prefix of `low` chars); `None`
    // means nothing fits beside the ellipsis.
    match low.checked_sub(1).map(|index| boundaries[index]) {
        Some(best) => format!("{}…", &title[..best]),
        None => String::new(),
    }
}

/// Longest beginning of `title` that fits `available` px, with `…` when cut; measured through a
/// GDI font created from `style`/`scale`. CONTRACT: returns `title` unchanged when it fits or when
/// font creation fails (`font.0.is_null()`); `""` when `available <= 0` or nothing fits beside
/// `…`. Used by `src/text/pin_chrome/playlist.rs` (name/facts/search fitting), not by
/// `caption_text_layout` (which uses `fit_text_with`).
pub(super) fn fit_title(
    surface: &DibSurface,
    style: &text_paint::TextStyle,
    title: &str,
    available: i32,
    scale: f32,
) -> String {
    if available <= 0 {
        return String::new();
    }

    unsafe {
        let font = text_paint::create_font(
            text_paint::scaled(text_paint::LEVEL_FONT_PIXELS[style.level as usize], scale),
            style,
        );
        if font.0.is_null() {
            return title.to_string();
        }

        let previous = SelectObject(surface.dc, font);

        // Reuse one UTF-16 buffer for every measurement below: avoids a Vec allocation per probe
        // while fitting runs repeatedly during a paint.
        let mut wide: Vec<u16> = Vec::new();
        let measured = |text: &str, wide: &mut Vec<u16>| -> i32 {
            wide.clear();
            wide.extend(text.encode_utf16());
            if wide.is_empty() {
                return 0;
            }
            let mut extent = SIZE::default();
            if GetTextExtentPoint32W(surface.dc, wide, &mut extent).as_bool() {
                extent.cx
            } else {
                0
            }
        };

        let full = measured(title, &mut wide);
        let fitted = if full <= available {
            title.to_string()
        } else {
            let ellipsis = measured("…", &mut wide);
            let budget = (available - ellipsis).max(0);
            longest_prefix_that_fits(title, budget, &mut |text| measured(text, &mut wide))
        };

        let _ = SelectObject(surface.dc, previous);
        let _ = windows::Win32::Graphics::Gdi::DeleteObject(font);

        fitted
    }
}
