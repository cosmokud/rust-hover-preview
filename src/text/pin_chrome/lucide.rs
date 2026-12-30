//! Lucide icons drawn on the caption's own buttons (see
//! `src/text/pin_chrome/caption.rs::paint_glyph`): `ExternalLink` for `CaptionButton::OpenWith`,
//! `FileText` for `CaptionButton::FullMode`.
//!
//! `EXTERNAL_LINK_PATHS`/`FILE_TEXT_PATHS` are Lucide's stock SVG path data (24-unit viewbox, one
//! 2-unit round-capped stroke). No SVG rasterizer and no new dependency: `tokenize` + `parse_path`
//! support only the commands those paths use (`M L H V A Z`, upper and lower case; `arc_points`
//! samples `A` arcs at <= 11.25 degrees), `draw` maps viewbox points into the caption's glyph
//! square, and `src/text/pin_chrome/primitives.rs::stroke_polyline` stamps the union of each
//! subpath's capsules (round caps/joins, one anti-aliased coverage ramp per pixel, the same
//! coverage other chrome marks use).
//!
//! CONTRACT: each icon's ink fills the caption glyph square `paint_glyph` draws `Maximize` in —
//! `side = 2 * (span / 2).max(1) + 1` pixels, centred on `(center_x, center_y)`. `draw` fits the
//! icon's centerline with ONE scale for both axes (the tighter one) inside the square less half
//! the stroke, then centers it, so:
//! - the stroke's outer edge touches the square border on the constraining axis;
//! - the topmost and bottommost inked rows equal the maximize box's rows;
//! - `ExternalLink` (square centerline bounds) meets all four borders;
//! - `FileText` (16x20 centerline bounds, taller than wide) keeps Lucide's page proportions and is
//!   centered horizontally.
//!
//! A single viewbox scale would not work because the paths have different insets (`ExternalLink`
//! ink 2..22 on both axes; `FileText` ink 3..21 across, 1..23 vertically); only a per-icon fit
//! puts both marks' top/bottom rows on the maximize box's rows at every display scale.
//!
//! INVARIANT: stroke weight is `thickness.round().max(1.0)` (the whole-pixel weight of
//! `src/text/pin_chrome/primitives.rs::stroke_box`), and `stroke_polyline` is clipped to the glyph
//! square, so straight edges land on the square's rows/columns and no anti-aliased fringe leaks
//! past them (tested by
//! `src/text/pin_chrome/tests/caption.rs::lucide_marks_stand_on_the_maximize_rows_at_every_display_scale`).

use super::primitives::stroke_polyline;
use std::sync::OnceLock;
use windows::Win32::Foundation::RECT;

/// Which Lucide mark is being drawn.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum LucideIcon {
    /// Lucide `external-link`; caption `CaptionButton::OpenWith` (file handed to its default app).
    ExternalLink,
    /// Lucide `file-text`; caption `CaptionButton::FullMode` (toggle full/normal document mode).
    FileText,
}

impl LucideIcon {
    /// Centerline bounds of the icon's path in viewbox units, stroke excluded: `(min_x, min_y,
    /// max_x, max_y)`. Must match the stock path data: `ExternalLink` -> (3, 3, 21, 21),
    /// `FileText` -> (4, 2, 20, 22). `draw` adds half the stroke to each side when fitting.
    fn centerline_bounds(self) -> (f32, f32, f32, f32) {
        match self {
            LucideIcon::ExternalLink => (3.0, 3.0, 21.0, 21.0),
            LucideIcon::FileText => (4.0, 2.0, 20.0, 22.0),
        }
    }
}

/// Lucide's stock `external-link` path data verbatim; `centerline_bounds` mirrors its extents.
const EXTERNAL_LINK_PATHS: &[&str] = &[
    "M15 3h6v6",
    "M10 14 21 3",
    "M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6",
];

/// Lucide's stock `file-text` path data verbatim; `centerline_bounds` mirrors its extents.
const FILE_TEXT_PATHS: &[&str] = &[
    "M6 22a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8v12a2 2 0 0 1-2 2z",
    "M14 2v5a1 1 0 0 0 1 1h5",
    "M10 9H8",
    "M16 13H8",
    "M16 17H8",
];

/// Draw `icon` into caption pixel `buffer` (`width` pixels wide, BGRA premultiplied) centred on
/// `(center_x, center_y)`, fitted to the glyph square the caption's other marks are drawn in:
/// `span` is the glyph span in pixels (square side = `2 * (span / 2).max(1) + 1`), `thickness`
/// the stroke weight in pixels, `color` the ink.
///
/// CONTRACT: `buffer` must be the surface's full pixel slice (`width * height * 4` bytes for the
/// surface of width `width`); `put` bounds-checks every pixel and `stroke_polyline` clips to the
/// glyph square.
#[allow(clippy::too_many_arguments)]
pub(super) fn draw(
    buffer: &mut [u8],
    width: i32,
    icon: LucideIcon,
    center_x: i32,
    center_y: i32,
    span: i32,
    thickness: f32,
    color: [u8; 3],
) {
    let half = (span / 2).max(1);
    let side = 2 * half + 1;
    let left = center_x - half;
    let top = center_y - half;
    let right = left + side;
    let bottom = top + side;
    let clip = RECT {
        left,
        top,
        right,
        bottom,
    };

    // Whole-pixel stroke weight, matching the caption's other marks (`stroke_box` rounds its
    // thickness too): straight edges land on the square's rows/columns with full border coverage.
    let thickness = thickness.round().max(1.0);
    let half_stroke = thickness / 2.0;

    let (min_x, min_y, max_x, max_y) = icon.centerline_bounds();
    let inner_left = left as f32 + half_stroke;
    let inner_top = top as f32 + half_stroke;
    let inner_right = right as f32 - half_stroke;
    let inner_bottom = bottom as f32 - half_stroke;

    // One scale for both axes, the tighter one: the stroke's outer edge touches the square border
    // on the constraining axis; the other axis keeps Lucide's proportions and is centred between
    // the borders it does not reach.
    let scale = ((inner_right - inner_left) / (max_x - min_x))
        .min((inner_bottom - inner_top) / (max_y - min_y));
    let offset_x = (inner_left + inner_right) / 2.0 - (min_x + max_x) / 2.0 * scale;
    let offset_y = (inner_top + inner_bottom) / 2.0 - (min_y + max_y) / 2.0 * scale;

    for subpath in geometry(icon) {
        let points: Vec<(f32, f32)> = subpath
            .iter()
            .map(|&(x, y)| (offset_x + x * scale, offset_y + y * scale))
            .collect();
        stroke_polyline(buffer, width, &points, thickness, color, 1.0, clip);
    }
}

/// Viewbox-space subpaths of `icon`, parsed once per process (`OnceLock`); subpaths with fewer
/// than 2 points are dropped.
fn geometry(icon: LucideIcon) -> &'static [Vec<(f32, f32)>] {
    static EXTERNAL_LINK: OnceLock<Vec<Vec<(f32, f32)>>> = OnceLock::new();
    static FILE_TEXT: OnceLock<Vec<Vec<(f32, f32)>>> = OnceLock::new();

    let (slot, paths) = match icon {
        LucideIcon::ExternalLink => (&EXTERNAL_LINK, EXTERNAL_LINK_PATHS),
        LucideIcon::FileText => (&FILE_TEXT, FILE_TEXT_PATHS),
    };

    slot.get_or_init(|| {
        paths
            .iter()
            .flat_map(|path| parse_path(path))
            .filter(|subpath| subpath.len() >= 2)
            .collect()
    })
}

#[derive(Clone, Copy)]
enum Token {
    Command(u8),
    Number(f32),
}

/// Split Lucide path data into command bytes and numbers. Numbers may run together with signs and
/// decimal points (`.706`, `-2-2`) and accept `e`/`E` exponents; commas and ASCII whitespace are
/// separators.
fn tokenize(path: &str) -> Vec<Token> {
    let bytes = path.as_bytes();
    let mut tokens = Vec::new();
    let mut at = 0;

    while at < bytes.len() {
        let byte = bytes[at];
        if byte.is_ascii_whitespace() || byte == b',' {
            at += 1;
            continue;
        }
        if byte.is_ascii_alphabetic() {
            tokens.push(Token::Command(byte));
            at += 1;
            continue;
        }

        let start = at;
        if byte == b'+' || byte == b'-' {
            at += 1;
        }
        let mut saw_dot = false;
        while at < bytes.len() {
            let current = bytes[at];
            if current.is_ascii_digit() {
                at += 1;
            } else if current == b'.' && !saw_dot {
                saw_dot = true;
                at += 1;
            } else if (current == b'e' || current == b'E') && at > start {
                at += 1;
                if at < bytes.len() && (bytes[at] == b'+' || bytes[at] == b'-') {
                    at += 1;
                }
            } else {
                break;
            }
        }

        let text = std::str::from_utf8(&bytes[start..at]).unwrap_or("");
        if let Ok(value) = text.parse::<f32>() {
            tokens.push(Token::Number(value));
        } else if at == start {
            at += 1;
        }
    }

    tokens
}

fn take_number(tokens: &[Token], at: &mut usize) -> Option<f32> {
    match tokens.get(*at) {
        Some(Token::Number(value)) => {
            *at += 1;
            Some(*value)
        }
        _ => None,
    }
}

/// Parse one SVG path element's data into viewbox-space subpaths. Supports only `M L H V A Z`
/// (upper and lower case); an unknown command or a number with no active command ends the parse.
/// Coordinate pairs following `M`/`m` continue implicitly as `L`/`l`; `Z`/`z` closes the current
/// subpath back to its start point.
fn parse_path(path: &str) -> Vec<Vec<(f32, f32)>> {
    let tokens = tokenize(path);
    let mut subpaths = Vec::new();
    let mut current: Vec<(f32, f32)> = Vec::new();
    let mut position = (0.0f32, 0.0f32);
    let mut start = (0.0f32, 0.0f32);
    let mut command: Option<u8> = None;
    let mut at = 0;

    while at < tokens.len() {
        if let Token::Command(next) = tokens[at] {
            at += 1;
            if next == b'Z' || next == b'z' {
                if !current.is_empty() {
                    if current.last().copied() != Some(start) {
                        current.push(start);
                    }
                    subpaths.push(std::mem::take(&mut current));
                }
                position = start;
                command = None;
                continue;
            }
            command = Some(next);
            continue;
        }

        let Some(kind) = command else {
            break;
        };

        match kind {
            b'M' | b'm' => {
                let (Some(x), Some(y)) =
                    (take_number(&tokens, &mut at), take_number(&tokens, &mut at))
                else {
                    break;
                };
                if !current.is_empty() {
                    subpaths.push(std::mem::take(&mut current));
                }
                let next = if kind == b'm' {
                    (position.0 + x, position.1 + y)
                } else {
                    (x, y)
                };
                position = next;
                start = next;
                current.push(next);
                command = Some(if kind == b'm' { b'l' } else { b'L' });
            }
            b'L' | b'l' => {
                let (Some(x), Some(y)) =
                    (take_number(&tokens, &mut at), take_number(&tokens, &mut at))
                else {
                    break;
                };
                position = if kind == b'l' {
                    (position.0 + x, position.1 + y)
                } else {
                    (x, y)
                };
                current.push(position);
            }
            b'H' | b'h' => {
                let Some(x) = take_number(&tokens, &mut at) else {
                    break;
                };
                position.0 = if kind == b'h' { position.0 + x } else { x };
                current.push(position);
            }
            b'V' | b'v' => {
                let Some(y) = take_number(&tokens, &mut at) else {
                    break;
                };
                position.1 = if kind == b'v' { position.1 + y } else { y };
                current.push(position);
            }
            b'A' | b'a' => {
                let (
                    Some(rx),
                    Some(ry),
                    Some(rotation),
                    Some(large_arc),
                    Some(sweep),
                    Some(x),
                    Some(y),
                ) = (
                    take_number(&tokens, &mut at),
                    take_number(&tokens, &mut at),
                    take_number(&tokens, &mut at),
                    take_number(&tokens, &mut at),
                    take_number(&tokens, &mut at),
                    take_number(&tokens, &mut at),
                    take_number(&tokens, &mut at),
                )
                else {
                    break;
                };
                let to = if kind == b'a' {
                    (position.0 + x, position.1 + y)
                } else {
                    (x, y)
                };
                for point in
                    arc_points(position, rx, ry, rotation, large_arc > 0.5, sweep > 0.5, to)
                {
                    current.push(point);
                }
                position = to;
            }
            _ => break,
        }
    }

    if !current.is_empty() {
        subpaths.push(current);
    }
    subpaths
}

/// Sample an elliptical SVG arc (`A`/`a` endpoint parameterization) from `from` to `to`, excluding
/// `from` and including `to`, in viewbox units. `rotation_degrees` is in degrees; `large_arc` and
/// `sweep` are the SVG flags. Returns empty for coincident endpoints and `[to]` for a zero radius;
/// applies the SVG radius-scaling and centre conversion. Step count is
/// `ceil(|delta| / (PI / 16)).max(2)`.
#[allow(clippy::too_many_arguments)]
fn arc_points(
    from: (f32, f32),
    rx: f32,
    ry: f32,
    rotation_degrees: f32,
    large_arc: bool,
    sweep: bool,
    to: (f32, f32),
) -> Vec<(f32, f32)> {
    let (mut rx, mut ry) = (rx.abs(), ry.abs());
    if (from.0 - to.0).abs() < f32::EPSILON && (from.1 - to.1).abs() < f32::EPSILON {
        return Vec::new();
    }
    if rx <= f32::EPSILON || ry <= f32::EPSILON {
        return vec![to];
    }

    let phi = rotation_degrees.to_radians();
    let (sin_phi, cos_phi) = (phi.sin(), phi.cos());
    let dx = (from.0 - to.0) / 2.0;
    let dy = (from.1 - to.1) / 2.0;
    let x1p = cos_phi * dx + sin_phi * dy;
    let y1p = -sin_phi * dx + cos_phi * dy;

    let lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
    if lambda > 1.0 {
        let root = lambda.sqrt();
        rx *= root;
        ry *= root;
    }

    let (rx2, ry2) = (rx * rx, ry * ry);
    let (x1p2, y1p2) = (x1p * x1p, y1p * y1p);
    let numerator = (rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2).max(0.0);
    let denominator = rx2 * y1p2 + ry2 * x1p2;
    let coefficient = if denominator <= f32::EPSILON {
        0.0
    } else {
        (numerator / denominator).sqrt()
    };
    let sign = if large_arc == sweep { -1.0 } else { 1.0 };
    let cxp = sign * coefficient * (rx * y1p / ry);
    let cyp = sign * coefficient * (-ry * x1p / rx);

    let cx = cos_phi * cxp - sin_phi * cyp + (from.0 + to.0) / 2.0;
    let cy = sin_phi * cxp + cos_phi * cyp + (from.1 + to.1) / 2.0;

    let angle_between = |ux: f32, uy: f32, vx: f32, vy: f32| -> f32 {
        let dot = ux * vx + uy * vy;
        let length = (ux * ux + uy * uy).sqrt() * (vx * vx + vy * vy).sqrt();
        if length <= f32::EPSILON {
            return 0.0;
        }
        let value = (dot / length).clamp(-1.0, 1.0).acos();
        if ux * vy - uy * vx < 0.0 {
            -value
        } else {
            value
        }
    };

    let start_x = (x1p - cxp) / rx;
    let start_y = (y1p - cyp) / ry;
    let end_x = (-x1p - cxp) / rx;
    let end_y = (-y1p - cyp) / ry;
    let theta1 = angle_between(1.0, 0.0, start_x, start_y);
    let mut delta = angle_between(start_x, start_y, end_x, end_y);
    if !sweep && delta > 0.0 {
        delta -= std::f32::consts::PI * 2.0;
    } else if sweep && delta < 0.0 {
        delta += std::f32::consts::PI * 2.0;
    }

    let steps = ((delta.abs() / (std::f32::consts::PI / 16.0)).ceil() as usize).max(2);
    let mut points = Vec::with_capacity(steps);
    for step in 1..=steps {
        let theta = theta1 + delta * (step as f32 / steps as f32);
        let ellipse_x = rx * theta.cos();
        let ellipse_y = ry * theta.sin();
        points.push((
            cos_phi * ellipse_x - sin_phi * ellipse_y + cx,
            sin_phi * ellipse_x + cos_phi * ellipse_y + cy,
        ));
    }
    points
}
