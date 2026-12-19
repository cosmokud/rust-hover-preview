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
//! The viewbox is mapped so the marks land on the same square as the caption's other glyphs:
//! the caption hands a mark a span in logical pixels, the other marks take the span plus one
//! pixel, and the Lucide paths are scaled a little past that square so a 20-unit path with its
//! two-unit stroke fills the same rows as the window's own marks (see `LUCIDE_FILL`).

use super::primitives::stroke_polyline;
use std::sync::OnceLock;

/// Which Lucide mark is being drawn.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum LucideIcon {
    /// Lucide `external-link`: the file handed to its default application.
    ExternalLink,
    /// Lucide `file-text`: the toggle between a document's full and normal modes.
    FileText,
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

/// How far past the glyph square the 24-unit viewbox is scaled so a Lucide mark's ink comes out
/// the height of the window's own marks: a 20-unit path plus its two-unit stroke fills 12.5
/// logical pixels where the glyph square is 11, which keeps a horizontal stroke on the row the
/// maximize box's top edge is on and its bottom on the row that box's bottom edge is on.
const LUCIDE_FILL: f32 = 1.17;

/// Draw `icon` into a caption buffer, centered on `(center_x, center_y)` and sized from the same
/// `span` every other glyph in the strip is asked for.
pub(super) fn draw(
    buffer: &mut [u8],
    width: i32,
    icon: LucideIcon,
    center_x: i32,
    center_y: i32,
    span: i32,
    color: [u8; 3],
) {
    let square = span as f32 + 1.0;
    let scale = square * LUCIDE_FILL / 24.0;
    let origin_x = center_x as f32 + 0.5;
    let origin_y = center_y as f32 + 0.5;
    let stroke = 2.0 * scale;

    for subpath in geometry(icon) {
        let points: Vec<(f32, f32)> = subpath
            .iter()
            .map(|&(x, y)| (origin_x + (x - 12.0) * scale, origin_y + (y - 12.0) * scale))
            .collect();
        stroke_polyline(buffer, width, &points, stroke, color, 1.0);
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
