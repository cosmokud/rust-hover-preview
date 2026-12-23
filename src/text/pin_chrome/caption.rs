//! The strip above a pinned preview's media: the bar, the buttons standing against its right
//! edge, and the name of what is pinned.
//!
//! The window's own three - minimize, maximize or restore, close - are where Windows puts them,
//! and the pin's own are packed to their left: the file before this one, the file after it, the
//! Full Mode toggle a document offers, the file handed to whatever the machine has filed it
//! under, and the file handed to a program named out loud. Both groups are measured off the
//! window's three alone (`button_boxes`), so a close button that moved because a pin grew a walk
//! is not a close button in a new place on every caption the moment this app was updated.
//!
//! A caption never disappears for being narrow. As a window is narrowed the name is cut, then given
//! up, and then the buttons go one at a time from the left, in the order `CaptionButton` writes them,
//! so that close - the one button a window cannot be without - is the last to go and the strip itself
//! outlasts every one of them. A caption too narrow even for close is a bare bar: the background and
//! its hairline, with nothing on it to press.
//!
//! A strip is kept whole and copied rather than drawn again when it is asked for twice unchanged,
//! because a pinned window repaints sixty times a second to move a playhead that is drawn on the
//! bar rather than on this (`CaptionStrip`). What a button says is not drawn here at all: a tooltip
//! is a panel over the media below the strip, and the window owns where it goes (see `bubble`).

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

/// How much room a caption needs beside its buttons for a run of text to be a name rather than a
/// stub: three characters and the ellipsis that says the rest of it was cut, at the caption's own
/// face.
///
/// It is written in logical pixels rather than measured, which is the one thing about it worth saying:
/// the question is asked of a window's width on the road a *press* takes as well as on the road a
/// paint takes, and a paint's own answer would be a font create, a `GetTextExtentPoint32W` and a font
/// delete on every pointer move across a caption. What it is for is the width at which a name stops
/// being worth saying, and no name that matters is longer or shorter than another by this much.
pub(super) const TITLE_MIN_PIXELS: f32 = 42.0;

/// How wide a caption button is, in the units a display's scale multiplies: the width
/// Windows 11 gives one, so the three land where a hand expects them.
pub(super) const BUTTON_PIXELS: f32 = 46.0;

const TITLE_PADDING_PIXELS: f32 = 12.0;

/// The loading arc at the left of the name, in logical pixels at the caption's own scale:
/// its ring's radius, stroke and halo, and the gap the name keeps from its box. The arc is
/// the band arc's own drawing at the size a strip has room for — a caption is one row
/// tall, so a ring of the band's twenty pixels would be taller than the strip that carries
/// it.
const SPINNER_RADIUS_PIXELS: f32 = 7.0;
const SPINNER_STROKE_PIXELS: f32 = 2.0;
const SPINNER_HALO_PIXELS: f32 = 2.0;
const SPINNER_GAP_PIXELS: f32 = 6.0;

/// How far a loading arc's box reaches each side of its centre, in logical pixels: the
/// ring, its stroke and its halo, and one pixel more for the edge it fades out over — the
/// box the drawing walks is this either side of the centre.
fn spinner_reach(scale: f32) -> f32 {
    (SPINNER_RADIUS_PIXELS + SPINNER_STROKE_PIXELS + SPINNER_HALO_PIXELS + 1.0) * scale
}

/// How far right of its usual place the name starts while a loading arc is up: the arc's
/// box and the gap after it, so the name is pushed right clear of the ring rather than
/// drawn through it. Nothing where no arc is up.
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

/// Draw the loading arc into a caption surface at the left of the name, at `angle`: the
/// same sweep and easing the band arc is drawn with (`paint_pin_spinner`) at a caption's
/// size, in the strip's own ink over a wash of its hover colour — the two colours every
/// other mark on the strip is read in, so the arc is legible on either theme without
/// asking the band's white-over-dark for a third ink.
///
/// The surface is sealed opaque after the title is drawn (`paint_caption`), so the pixels
/// written here are the strip's own colours at full coverage rather than coverage over
/// whatever is behind the strip.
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
            // The surface is BGRA the way every strip is drawn (see the seal in
            // `paint_caption`), and the palette's colours are RGB triples.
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

/// How wide a run of text is in a caption's face at a display's scale, measured through the
/// same font the run is drawn in.
///
/// It is a question rather than an estimate because the text is a program's name: "Open With
/// Adobe Photoshop" and "Open With Photos" are nowhere near the same width, and a panel sized
/// for one of them clips the other.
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

/// The buttons a caption carries, in the order they sit in: the two or three that are a
/// window's own — minimize, maximize or restore, close — and the three that are a pin's,
/// packed to their left.
///
/// The window's are the ones a hand has been reaching for on every window on the desktop,
/// and they are where Windows puts them. The pin's are new: the file before this one, the
/// file after it, and the file handed to whatever the machine has filed it under (see
/// `preview_window::pin_navigation`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum CaptionButton {
    /// The file before the one pinned, in the order the folder it was taken up in is
    /// showing them.
    Previous,
    /// The file after the one pinned, the same walk the other way.
    Next,
    /// Turn this document pin between the full view Chromium's viewer draws and the single page
    /// this app draws itself — the caption's own button for `Document → Pin Mode → Full Mode`,
    /// offered by the kinds a pin can hold whole (`pin_bubble::a_document_kind`). It stands to
    /// the left of `OpenWith`, the first of the file's own actions, and is highlighted while the
    /// pin is in Full Mode the way **Always On Top** is while the window is kept on top.
    FullMode,
    /// Hand the pinned file to whatever the Shell has filed it under. A pin previews a file
    /// rather than opening it, so this is the only way out of it into the program that owns
    /// the format.
    OpenWith,
    /// Hand the pinned file to a program the user names out loud, rather than to the one the
    /// machine has settled on. Beside `OpenWith` because the two are the same gesture two
    /// directions: this one opens the Shell's own list of what could open it, which is the only
    /// way into a second program when the default is the wrong one — the button beside it can
    /// only ever reach the one the Shell has already chosen.
    OpenWithList,
    /// Keep the pinned window on top of all other windows.
    AlwaysOnTop,
    /// Hand this window to a process of its own, where the file in it is nobody's preview: no
    /// hover, no listing, nothing this app's Explorer watch can reach (see
    /// `ui::preview_window::pin_detach` and `app::detach`).
    ///
    /// It sits at the seam between the two groups — after the pin's own five, before the window's
    /// own three — because that is what it is: a road out of *being a pin* rather than one of the
    /// two things the groups are about.
    Detach,
    Minimize,
    Maximize,
    Close,
}

/// What a caption is drawn from: the name of what is pinned, whether it is maximized, whether it
/// offers a maximize at all, which button the pointer is on, and whether the window is a page of
/// text that cannot be written to.
pub(crate) struct Caption<'a> {
    pub(crate) title: &'a str,
    /// What the caption says after the file's name — its kind, its size, its length and shape and
    /// the rest the `Information → Verbosity → Pin Mode` mode names — or nothing where the mode is `Filename Only`
    /// or the file has nothing more to say. Drawn in the strip's numbers' ink after a `·`
    /// separator, cut with an ellipsis where it will not fit whole; a name too long for the strip
    /// keeps the name and leaves the facts for the name's tooltip (see `caption_text_layout`).
    pub(crate) detail: &'a str,
    pub(crate) maximized: bool,
    /// Whether this pin is a page of text, which is the one kind whose caption says **Read only**.
    ///
    /// It is the kind rather than a setting: the page is a view of a file, so there is nothing a
    /// reader could type into it and nothing a `Ctrl`+`X` could cut, and a caption that said so is
    /// what tells a window that ignores a keystroke from one that has stopped answering (see
    /// `page_marks`).
    pub(crate) read_only: bool,
    /// Whether this pin has a maximum to go to. A sound's card does not: the card is its own
    /// size, so there is no larger box to give it and the button would be one that does nothing
    /// (see `pin_frame`).
    pub(crate) maximizable: bool,
    /// Whether this pin's **Detach** button is a hand's to have. A window of its own has no more to
    /// hand over: it *is* the window the pin was made into, so its own detach answers nothing and
    /// says so in the ink a state of the window's own is read in rather than the ink of a choice it
    /// still offers (see `app::detach`, `ui::preview_window::pin_detach` and `paint_button`).
    ///
    /// It is the same kind of fact as `maximizable` — a button the strip carries and the window has
    /// no use for — and it is said by the ink rather than by leaving the button out, so that the row
    /// of buttons does not move under a hand the moment the window it is on became a window of its
    /// own.
    pub(crate) detachable: bool,
    pub(crate) always_on_top: bool,
    /// Whether this pin offers the **Full Mode** button, and which mode its document is held in:
    /// `Some(true)` is full mode (the highlighted state), `Some(false)` is the single page, and
    /// `None` is a kind that has no full mode to toggle and carries no such button at all.
    pub(crate) full_mode: Option<bool>,
    pub(crate) hovered: Option<CaptionButton>,
    pub(crate) pressed: Option<CaptionButton>,
    /// The angle a loading arc at the left of the name has turned to, where the pin is
    /// waiting for a file: drawn there, in the strip's own pixels, because the band's own
    /// arc is somebody else's window to cover where a viewer stands in it (see
    /// `paint_caption`). The name is pushed right by the arc's width while it is up.
    pub(crate) loading: Option<f32>,
}

/// Where a caption's buttons are, in the caption's own coordinates: each one's box, left to
/// right. They are the caption's own height and sit against its right edge, which is where a
/// hand goes for a window it wants to close — and the same place Windows puts them.
///
/// A caption without a maximize carries two buttons rather than three, and the two it carries
/// keep their own places at that edge: closing a window is a gesture made by position, and a
/// close button that moved because the window it is on has nothing to maximize would be a
/// window whose close button is where a maximize is on every other one.
///
/// The buttons a caption carries in the order they sit in, left to right: the pin's own five —
/// the file before, the file after, the Full Mode toggle where the kind offers one, the file
/// opened by whatever the machine has filed it under, and the file opened by a program named out
/// loud — and then the window's own.
///
/// That order is the order they are given up in, reversed, which is why it is written down once
/// (see `button_boxes`): close is the last button on the right and the last to go.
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

/// How many buttons a caption carries when every one of them fits, which is the width at which a
/// caption is whole (see `buttons_fit`).
fn full_kind_count(maximizable: bool, full_mode_offered: bool) -> usize {
    caption_button_kinds(maximizable, full_mode_offered).len()
}

/// The buttons a caption's width has room for: as many of `caption_button_kinds` as fit at one
/// button's width, taken from the right, so the ones a window is owed longest are the ones left.
///
/// Buttons are never shrunk to fit: a hand's memory of where close is is a memory of a button the
/// width Windows gives one, and a row of narrower targets is a row of targets found rather than
/// reached for. So a caption that runs out of room loses buttons from the left end of the ordering
/// — `Previous` first, `Close` last — one at a time, each survivor keeping its own button's width
/// and the right edge of the strip.
///
/// A width with room for none of them is a bare bar: no buttons at all, and the strip's background
/// is what a caption too narrow even for close still draws (see `paint_caption`).
pub(crate) fn button_boxes(
    width: i32,
    height: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
) -> Vec<CaptionButtonBox> {
    let kinds = caption_button_kinds(maximizable, full_mode_offered);
    // One size, measured once: the buttons a caption carries are all this width whatever else the
    // caption is doing (see the module documentation on the window's group keeping its places).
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

/// Whether a caption of this width carries every button it has, which is what a name needs beside
/// it: a name that came back while a button was still missing would be a title bar that shifted its
/// own buttons every time a window was dragged a few pixels wider, and the widened window would
/// still be one whose close button was not where it was drawn a moment ago.
pub(super) fn buttons_fit(
    width: i32,
    dpi: u32,
    maximizable: bool,
    full_mode_offered: bool,
) -> bool {
    button_boxes(width, 1, dpi, maximizable, full_mode_offered).len()
        == full_kind_count(maximizable, full_mode_offered)
}

/// The room a caption's buttons take as **one** box, for a caller that has to answer for a point
/// without this module's layout: the buttons sit against the right edge, one button's width each and
/// with no gap between them, so the ones a width kept are a rectangle and only the *number* kept is a
/// walk (see `button_boxes`).
///
/// It is that walk's answer and not arithmetic of its own — the count it keeps is the count `button_boxes`
/// keeps, at the same width, taken from the same end. What it is for is the hook, which reads a press on
/// a pin's caption as a press on the listing behind it unless it is told where the buttons are, and which
/// cannot build this `Vec` inside its own callback (see `ui::preview_window::publish_pin_button_boxes`).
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

/// One caption button and the box it occupies.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) struct CaptionButtonBox {
    pub(crate) kind: CaptionButton,
    pub(crate) rect: RECT,
}

/// Which button a point in the caption's own coordinates is on, if any.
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

/// The room a caption has for the name of what is pinned: what is left of its width once its buttons
/// have taken their side of it and the padding at either end of the run has been given up.
///
/// It is `button_boxes`' answer rather than an arithmetic of its own, because the two have to be one
/// answer: a room measured beside a group of buttons the caption was not drawn with is a name that
/// either runs under the buttons or stops short of them.
pub(crate) fn title_room(width: i32, dpi: u32, maximizable: bool, full_mode_offered: bool) -> i32 {
    // The height is a stand-in and not a measurement: only a button's left edge is read below, and a
    // button's left edge is its kind's own packing against the right of the strip.
    let buttons = button_boxes(width, 1, dpi, maximizable, full_mode_offered);
    let right = buttons
        .iter()
        .map(|button| button.rect.left)
        .min()
        .unwrap_or(width);

    right - 2 * super::primitives::DpiScale::from_dpi(dpi).scaled(TITLE_PADDING_PIXELS as i32)
}

/// Title room beside the **Read only** pill using `measurer` at `dpi`.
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

/// The same room for a caption that carries the **Read only** pill: the pill's own measured width
/// and the gaps it keeps off the name and buttons come out of what the name has left.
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

/// Whether a caption of this width can be shown at all, which is a question asked of two roads at
/// once: the strip is drawn on one, and a press is answered on the other (see `pinned_paint` and
/// `pinned_caption_geometry`).
///
/// It is every width a real window can have. A caption never gives itself up for being narrow: the name
/// is cut first, which is `fit_title`'s own business and happens below `TITLE_MIN_PIXELS`; then the name
/// goes altogether, because a name with room for two characters in it is not a name and an ellipsis
/// alone says nothing about anything; and then the buttons go one at a time from the left, `Previous`
/// first and `Close` last, so that the strip is still a strip with nothing on it before it is nothing at
/// all (see `button_boxes`). A band of a bare bar is what a window owes the pin that is its own, and a
/// caption that vanished would be a title bar that came and went with a drag.
pub(crate) fn caption_fits(width: i32, _dpi: u32, _maximizable: bool) -> bool {
    width > 0
}

/// Whether there is room in a caption to say the name of what is pinned at all, which is the step
/// above the one that gives the buttons up: a name cut to two characters and an ellipsis is not a name,
/// and one the caption cannot say is one it is better off without.
///
/// The name is only said of a caption that carries every one of its buttons (`buttons_fit`). A name that
/// came back the moment there was room for it beside the buttons that were left would be a title bar
/// whose buttons moved out from under a hand still reaching for one, every few pixels of a drag.
pub(crate) fn title_fits(width: i32, dpi: u32, maximizable: bool, full_mode_offered: bool) -> bool {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let least = text_paint::scaled(TITLE_MIN_PIXELS as i32, scale);

    buttons_fit(width, dpi, maximizable, full_mode_offered)
        && title_room(width, dpi, maximizable, full_mode_offered) >= least
}

/// The same question for a caption carrying the **Read only** pill: a name and a pill together, at the
/// room the pill leaves. A caption too narrow for the two keeps the name and gives the pill up — the
/// pill is what the strip is saying about the file, and a strip that cannot say the file's name has
/// nothing for the pill to be about. It follows the name it describes, so it is given up wherever the
/// name is (see `title_fits`).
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

/// The mark between the file's name and the facts that follow it, in the strip's numbers' ink.
///
/// It is its own run rather than the first characters of the facts: the name and the facts are two
/// things a hand reads and, on a strip narrow enough to cut either, they are fitted separately so
/// that the mark is shown only where there is a run of facts after it to mark off.
const TITLE_DETAIL_SEPARATOR: &str = " · ";

/// One run of caption text after fitting: what is drawn, where its first column stands and how
/// wide the fitted run measured. The box a pointer is answered against is this run's own columns
/// rather than the room to the caption's edge, so the empty strip beside a short name is not a
/// name and the bare strip beside a cut one is not a fact.
#[derive(Clone, Debug)]
pub(crate) struct CaptionTextRun {
    pub(crate) text: String,
    pub(crate) left: i32,
    pub(crate) width: i32,
}

/// Which part of a caption's written line a point is on.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum CaptionTextPart {
    /// The file's name. It is also the empty title room of a caption narrowed past its name,
    /// where the pointer asks for the file's name and facts together (see `tooltip_part_at`).
    Filename,
    /// The separator or the facts after the name — the whole run that follows the name, so that
    /// the mark and the facts it introduces are one handle to the pointer.
    Detail,
}

/// Where each piece of a caption's written line was laid out, and what it was drawn as: the
/// read-only pill, the name, the separator after it, the facts and whether the whole run of facts
/// fitted.
///
/// It is one answer rather than the painter's own arithmetic read again by the pointer, because
/// the two have to agree: a hover that named one pixel of the strip while the glyphs stood at
/// another is a tooltip on nothing, and a right-click that opened the copy rows beside the name is
/// a menu about a file the hand was not aimed at (see `caption_text_layout`, `pinned_caption_text_layout`
/// and `pin_chrome::paint_caption`).
#[derive(Clone, Debug)]
pub(crate) struct CaptionTextLayout {
    pub(crate) pill: Option<RECT>,
    pub(crate) left: i32,
    pub(crate) right: i32,
    pub(crate) top: i32,
    pub(crate) cell: i32,
    pub(crate) height: i32,
    pub(crate) title: Option<CaptionTextRun>,
    pub(crate) separator: Option<CaptionTextRun>,
    pub(crate) detail: Option<CaptionTextRun>,
    /// Whether the whole run of facts is drawn: true where the file has no facts at all as well, so
    /// that the caller reads it beside the detail string rather than instead of it.
    pub(crate) detail_complete: bool,
    /// The right edge of the room the written line had to itself: the buttons' left edge, or the
    /// read-only pill's where one stands. A caption narrowed past its own name draws nothing at
    /// all, and the empty strip left of this edge is still the room the name would stand in (see
    /// `tooltip_part_at`).
    pub(crate) name_right: i32,
    /// Whether there was a written line to draw at all — a file's name or facts to say. A caption
    /// too narrow to draw either still owes that line to the pointer over its empty title room.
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
    /// Which part of the written line a point in the caption's own coordinates is on.
    ///
    /// The vertical answer is the whole of the strip's row: the letters are centred in it and a
    /// hand aiming at a word does not have to land in the few rows between its ascenders and
    /// descenders. The columns are the fitted run's own, so a hand past the end of the name is on
    /// nothing rather than on a word the strip did not write.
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

    /// Which part of the written line a point asks for a tooltip for, or nothing where the
    /// pointer is not on a run that has something more to say.
    ///
    /// The runs themselves answer as `part_at` does: the facts where they are drawn, and the
    /// name where the facts did not fit whole beside it. A caption narrowed until even its name
    /// is gone draws no run at all, and the pointer over the empty room left of its buttons is
    /// still owed the caption's whole line there (see `caption_text_tooltip_target`).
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

    /// The box the named run occupies, for a tooltip's anchor: the whole caption row at the run's
    /// own columns, so the panel hangs off the strip rather than off the few pixel rows of a text
    /// cell. A caption narrowed past its name anchors the empty title room at its left instead,
    /// where the pointer asked for the line (see `tooltip_part_at`).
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
    /// The last caption text layout asked for, by every input its arithmetic reads: the pointer's
    /// own moves across the strip ask the same question as the paint, and measuring a font per move
    /// is the one cost a caption should not pay. One entry is kept because one pin is in hand on a
    /// thread at a time, and a repaint that changes nothing copies it rather than guessing. It is
    /// released with the strip cache (`release_caption_surface`).
    static CAPTION_TEXT_LAYOUT: RefCell<Option<(CaptionTextLayoutKey, CaptionTextLayout)>> =
        const { RefCell::new(None) };
}

/// Lay out a caption's written line: the name first, and the facts after it with the separator
/// between them, each fitted to its own room.
///
/// **The name has the strip first.** A name that fits is drawn whole; the facts take whatever room
/// is left after the separator and are cut with an ellipsis where they do not fit whole; and a name
/// longer than the room is cut with an ellipsis and the facts are left for the tooltip, because a
/// caption that cut the name further to say a fact about the file would be a title bar that stopped
/// saying which file it was. Where there is no room even for an ellipsis of facts after the
/// separator, neither the separator nor the facts are drawn — the caption reads as its name alone,
/// and the facts are the name's tooltip (see `pin_chrome_layout` and `paint_pin_tooltip`).
///
/// A caption with no facts — `Filename Only` and a file with nothing to say — draws the name alone
/// and no separator at all; the separator is not a fixed part of the strip but the mark of a run
/// that is there.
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

/// What a caption's text tooltip says for the part of the line the pointer is on.
///
/// The facts say their own whole wording wherever they are drawn. The name — and the empty title
/// room of a caption too narrow to draw even that — says the caption's whole line, the file's
/// name and the facts after it with the separator the strip itself draws, because that is the
/// part the strip could not say whole and the tooltip is where the rest is read.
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

/// Lay out a hover chrome bar's written line: the name first at the strip's left padding, then
/// the facts after it, with the same fitting and separator as a pin caption — but over the full
/// width, because a hover's bar carries no command buttons, read-only pill or loading arc.
/// The width a hover chrome bar needs to show `title` and `detail` whole at `dpi`: the two runs
/// with their separator and the bar's padding, which is what a vertical single-line info panel
/// is sized to. A bar with no title draws nothing else, so only its padding is needed.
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

/// Paint the chrome bar a hovered preview wears: a title bar carrying the file's name and,
/// under the hover's own verbosity, its facts — with no command buttons. `opacity` is the bar's
/// overall alpha as a byte: `255` draws the opaque `Chrome Bar`, a lower value the translucent
/// one whose transparency `hover_chrome_transparency` names. The painted pixels are sealed opaque
/// first and then scaled premultiplied by `opacity`, so the whole strip — text included — fades
/// together over whatever preview stands behind it.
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

/// Paint a single-line Info Panel: the same strip as `paint_hover_chrome`, with its captioned
/// facts inked as caption names and values rather than as one run.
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

/// Whether the facts after a name are bare values or captioned facts whose caption names have
/// an ink of their own.
#[derive(Clone, Copy, PartialEq, Eq)]
enum DetailInk {
    /// A pin caption's or a bare chrome bar's facts, in the theme's numbers' ink.
    Plain,
    /// An info panel's captioned facts: each caption name in the caption ink and its value in
    /// the values' ink (see `ChromePalette::info_caption_ink` and `info_value_ink`).
    Captioned,
}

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

/// Paint a caption into a surface the size of the strip: the bar, the three buttons with
/// whatever state the pointer has put them in, and the name of what is pinned.
pub(crate) fn paint_caption(
    surface: &DibSurface,
    palette: &ChromePalette,
    caption: &Caption,
    dpi: u32,
) {
    let length = surface.width as usize * surface.height as usize * 4;

    // Copied rather than drawn again where the same strip has been asked for before, which is
    // what a repaint is: a pinned window repaints sixty times a second to move a playhead that
    // is drawn on the bar and not on this, and a caption that redrew its own name every one of
    // those frames paid a font create and delete, a handful of `GetTextExtentPoint32W` and a
    // per-pixel walk of every glyph to arrive at the same bytes.
    //
    // The key is every input the drawing below reads, not the ones that seemed to matter: the
    // size and the scale, the four theme colors, the name, and which button the pointer is on
    // and holding down. A key missing the hovered or pressed button would be a caption whose
    // button kept the wash it had when the pointer first crossed it and never gave it back.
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

    // A hairline along the bottom, so the caption reads as a strip over a picture of any
    // color rather than dissolving into one that happens to match it.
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

    // The **Read only** pill, the name and the facts after it are all laid out from the one
    // strip's own answer (see `caption_text_layout`): the pill is drawn first so that the name's
    // own room stops short of it, then the strip's loading arc, then the written line. A caption
    // too narrow for the pill and the name together keeps the name and gives the pill up, which
    // the layout itself has already answered.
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
    // The loading arc stands at the left of the name, in the strip's own rows: drawn before
    // the name so the name's room stops short of its box (see `paint_loading_arc`). It is
    // the wait a band arc cannot be seen through — a viewer standing in the band covers
    // the band's middle, which is where that arc is painted.
    if let Some(angle) = caption.loading {
        paint_loading_arc(surface, palette, angle, scale);
    }
    paint_title(surface, palette, &layout, scale);

    // The tooltip is not drawn here: it is a panel of its own hanging below the strip, over
    // the media, and is the window's own business to place (see `tooltip_layout`). All this
    // hands over is which button the name belongs to and what it says.
    //
    // GDI leaves the alpha byte of everything it draws at zero, and a caption is opaque wherever
    // it is painted, so the strip's own coverage is handed back here — after the last of the
    // text rather than after each run, because a caption whose title was sealed and whose
    // tooltip was sealed separately would leave the tooltip's run as a hole in the bar (see the
    // module documentation).
    let pixels = unsafe { std::slice::from_raw_parts_mut(surface_pixels(surface), length) };
    for pixel in pixels.as_chunks_mut::<4>().0 {
        pixel[3] = 255;
    }

    // Kept as it stands rather than as the drawing that made it, so what the next repaint of
    // this same strip copies is the bytes the eye has already been shown — including the
    // coverage the seal above has just handed back, which a copy of the strip before it would
    // not have carried.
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

// One caption strip kept whole, with everything it was drawn from.
//
// Kept per thread because a strip is painted into a surface the preview thread owns and read
// back off that same one: one cache shared between two windows would be handing each of them
// the other's pixels.
thread_local! {
    static CAPTION_STRIP: RefCell<Option<CaptionStrip>> = const { RefCell::new(None) };
}

/// Give back the caption strip this thread keeps between paints, once nothing of this app's is
/// on screen (see `release_idle_surfaces`). The next caption paint builds it again.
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

/// A caption strip, and the whole of what it was drawn from.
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
    pixels: Vec<u8>,
}

impl CaptionStrip {
    /// Whether this strip is the one asked for: every input the drawing reads, so a theme
    /// change, a resized window, another display's scale, another file, or a pointer that has
    /// moved onto — or off — a button all of them redraw rather than copy.
    ///
    /// All four theme colors are compared and not only the two the strip's own pixels are mostly
    /// made of, because the close button is washed with a red that does not come from the theme
    /// at all, every other wash is the background moved toward the text — which branches on
    /// `dark` — and the two buttons that say a state of the window's own are drawn in the numbers'
    /// ink. A key left off the background would hand a dark theme's caption to a light one,
    /// and one left off the hovered button would leave the wash under a pointer that has since
    /// walked away.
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

fn paint_button(
    surface: &DibSurface,
    palette: &ChromePalette,
    caption: &Caption,
    button: CaptionButtonBox,
    scale: f32,
) {
    // A button the window does not offer anymore is not one a press or a pointer can be on: nothing
    // in answer to the hand is washed under it, and the ink it keeps is the one that says what became
    // of the window rather than a choice it is still offering (see `Caption::detachable`). A caption
    // with no document mode to toggle carries no `FullMode` box at all, so the box list already keeps
    // that button off every other kind; a detached window keeps its Detach box in its old place as a
    // spent road, while Full Mode stays a live switch there — the window's own process repins it.
    let offered = (caption.detachable || button.kind != CaptionButton::Detach)
        && (caption.full_mode.is_some() || button.kind != CaptionButton::FullMode);
    let pressed = offered && caption.pressed == Some(button.kind);
    let hovered = offered && caption.hovered == Some(button.kind);

    // The buttons that say a state of the window's own rather than a choice it still offers — that
    // it is kept on top, that it is a window of its own, that its document is held whole — stand in a
    // wash in every state, because a button that is saying something about the window is not a bare
    // button waiting for a hand. The ink they are drawn in is the one those states are read in, and
    // it is the ink the same two window buttons wear on a sound's card rather than the strip's own
    // (see `ChromePalette::number` and `audio_preview::page`).
    //
    // A window of its own is one whose detach has nothing left to hand over, which is the same question
    // as `Caption::detachable` answered the other way: the mark keeps saying what became of the window,
    // in the same ink and the same wash as the pin beside it, while a press on it reaches
    // `pin_detach::detach_the_pinned_window` and is refused there.
    //
    // A document held whole in Chromium's viewer is the third such state: its mark stands in the
    // same wash and the same numbers' ink as **Always On Top** while it is in Full Mode, and goes
    // back to the faded ink of a button whose state is not in force when it is in normal mode.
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
        // The close button is washed with the red Windows washes it with, whichever theme is
        // in use: it is the one button whose meaning does not depend on the palette. The
        // other two are washed with the theme's own background moved a step toward its text.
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

    // The inks that are not the strip's own: the white a washed close cross is drawn in, the one a state
    // of the window's own is read in — lit a step further toward white while the hand is on it, the way
    // the same button is drawn on a sound's card — and the faded ink of the pin button that says the
    // window is not kept on top.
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
        // The restore glyph: the window behind, then the window in front of it, the way
        // Windows draws the pair. A button that means "restore" is the one on a window that
        // is maximized.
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

fn paint_title(
    surface: &DibSurface,
    palette: &ChromePalette,
    layout: &CaptionTextLayout,
    scale: f32,
) {
    paint_title_in(surface, palette, layout, scale, DetailInk::Plain);
}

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

/// The longest beginning of `title` that fits `budget` pixels, with an ellipsis after it.
///
/// Searched rather than walked. A prefix only ever gets wider, so the longest beginning that
/// fits is found in about seven measurements whatever the length of the name — where walking it
/// was one `GetTextExtentPoint32W` per character, over a deep folder path, on every repaint
/// that only moved a playhead.
///
/// It asks a `width` rather than a font, which is what let it be tested at all: the walk it
/// replaced and the search that replaced it had each been written out a second time in the
/// tests, so the tests agreed with the search and said nothing whatever about the one the
/// caption is actually drawn from. One definition, two callers, is the only shape in which
/// breaking this one is visible.
///
/// A name whose first character is already too wide for the ellipsis is not a name with room
/// cut off it, so nothing comes back rather than an ellipsis alone.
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

    // How many of the boundaries fit, which is the one the walk used to arrive at by stopping at
    // the first that did not.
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

    // The last boundary is the one before the final character: a name cut at the very last
    // character is a name with a character missing, and it is cut where the width ran out
    // rather than as late as it could be.
    match low.checked_sub(1).map(|index| boundaries[index]) {
        Some(best) => format!("{}…", &title[..best]),
        None => String::new(),
    }
}

/// The longest beginning of `title` that fits `available` pixels, with an ellipsis after it
/// where any of the name had to be left out. Measured rather than guessed: a caption is the
/// file's own name, and a name cut by a character count is either a name with room to spare
/// or one whose end was cut off twice.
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

        // One buffer for every measurement below, filled in place. A caption is repainted on
        // every pointer move across it, and the alternative was an allocation per measurement.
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
