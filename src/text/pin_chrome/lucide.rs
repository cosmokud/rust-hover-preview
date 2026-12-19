//! The Lucide icons the caption's own buttons are drawn with.
//!
//! Lucide's SVG paths are a 24-unit viewbox struck with one two-unit round-capped stroke.
//! Nothing here rasterizes an SVG: the path data for the two icons this app uses is parsed by
//! the small parser below — the commands those paths need are `M`, `L`, `H`, `V`, `A` and `Z` —
//! and each subpath is stamped with `stroke_polyline`, which takes the union of its capsules so
//! round caps and round joins come out as the one anti-aliased stroke Lucide draws and as the
//! same coverage every other mark in this chrome is painted with. No new dependency and no
//! browser window is involved.
//!
//! **Each icon's ink fills the caption's glyph square in Lucide's own proportions.** Its
//! centerline bounds are scaled by one factor — the tighter of the square's two axes — and
//! centered in the square the window's own maximize and close marks are drawn in, with half the
//! stroke on either side, so the topmost and bottommost inked rows are exactly the rows those
//! marks occupy and the stroke's outer edge touches the square's continuous border. The document
//! keeps the page's taller-than-wide ratio instead of being stretched across to the square's
//! width; the external link's ink is square, so it meets the square on all four borders. The
//! stroke is the whole-pixel weight the rest of the caption's marks are drawn at (see
//! `stroke_box`), which puts the marks' straight edges on the same rows and columns as the
//! window's own and makes the top and bottom rows solid rather than a sub-pixel fringe. A
//! per-icon normalization is used rather than one viewbox scale because Lucide's paths carry
//! different insets — the external link reaches its stroke to 2..22 while the document reaches
//! 1..23 vertically and 3..21 across — and only a per-icon fit puts both marks' top and bottom on
//! the maximize box's own rows at every display scale. `stroke_polyline` is clipped to the square
//! so no anti-aliased fringe leaks past those rows.

use super::primitives::stroke_polyline;
use std::sync::OnceLock;
use windows::Win32::Foundation::RECT;

/// Which Lucide mark is being drawn.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum LucideIcon {
    /// Lucide `external-link`: the file handed to its default application.
    ExternalLink,
    /// Lucide `file-text`: the toggle between a document's full and normal modes.
    FileText,
}

impl LucideIcon {
    /// The path centerline's own bounds in viewbox units, stroke excluded: `(min_x, min_y,
    /// max_x, max_y)`. Half the stroke is given to either side when the centerline is fitted
    /// into the glyph square.
    fn centerline_bounds(self) -> (f32, f32, f32, f32) {
        match self {
            LucideIcon::ExternalLink => (3.0, 3.0, 21.0, 21.0),
            LucideIcon::FileText => (4.0, 2.0, 20.0, 22.0),
        }
    }
}

/// Lucide's stock `external-link` path data, as its own SVG carries it.
const EXTERNAL_LINK_PATHS: &[&str] = &[
    "M15 3h6v6",
    "M10 14 21 3",
    "M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6",
];

/// Lucide's stock `file-text` path data, as its own SVG carries it.
const FILE_TEXT_PATHS: &[&str] = &[
    "M6 22a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8v12a2 2 0 0 1-2 2z",
    "M14 2v5a1 1 0 0 0 1 1h5",
    "M10 9H8",
    "M16 13H8",
    "M16 17H8",
];

/// Draw `icon` into a caption buffer, centered on `(center_x, center_y)` and sized to the glyph
/// square the other marks are drawn in: `span` is the glyph span, `thickness` the stroke weight
/// the caption's other marks are drawn at.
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

    // The caption's marks are drawn in whole pixels (see `stroke_box`), so the Lucide stroke is
    // the same weight: its straight edges then land on the square's own rows and columns, full
    // coverage on its border pixels, as the window's own marks do.
    let thickness = thickness.round().max(1.0);
    let half_stroke = thickness / 2.0;

    let (min_x, min_y, max_x, max_y) = icon.centerline_bounds();
    let inner_left = left as f32 + half_stroke;
    let inner_top = top as f32 + half_stroke;
    let inner_right = right as f32 - half_stroke;
    let inner_bottom = bottom as f32 - half_stroke;

    // One scale for both axes, the tighter of the two: the outer edge of the stroke lands on
    // the square's border on the constraining axis and the mark keeps Lucide's proportions on
    // the other, centered between the borders it does not reach.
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

/// The viewbox-space subpaths of `icon`, parsed once per process.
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

/// Split Lucide path data into command letters and numbers, with the signs and decimal points
/// numbers are allowed to run together with (`.706`, `-2-2`).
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

/// Parse one SVG path element's data into viewbox-space subpaths.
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

/// Sample an elliptical SVG arc from `from` to `to`, excluding `from` and including `to`.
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
