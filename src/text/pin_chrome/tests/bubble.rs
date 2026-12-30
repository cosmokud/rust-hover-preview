use super::*;

/// Fixture bubble side in pixels for most tests here (64 px): larger than the real
/// `PIN_BUBBLE_PIXELS` (44 logical px, `src/ui/preview_window/pin_chrome_layout.rs`) so face, ring
/// and glyph span several pixels; `draws_the_bubbles_faces` computes the real side per DPI from
/// `44 * dpi / 96`.
const SIDE: u32 = 64;

/// Bar levels used over a film frame in the visual dump (`draws_the_bubbles_faces`): a playing
/// film's bubble meter (`paint_bars`), wave 0.15..=0.9.
const BUBBLE_OVER_FRAME: [f32; BUBBLE_BARS] = [0.2, 0.5, 0.9, 0.75, 0.6, 0.35, 0.15];

/// Test palette (dark) with distinct background/foreground/accent so pixels read back as
/// unambiguously ring, face or mark.
fn palette() -> ChromePalette {
    ChromePalette {
        background: [24, 26, 32],
        foreground: [240, 240, 240],
        accent: [97, 175, 239],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    }
}

/// Paint a `SIDE × SIDE` bubble into a fresh zeroed buffer with `palette()` and the given `art`,
/// `bars`, `mark`; returns premultiplied BGRA bytes.
fn paint_bars(art: BubbleArt<'_>, bars: [f32; BUBBLE_BARS], mark: BubbleMark) -> Vec<u8> {
    let mut buffer = vec![0u8; (SIDE * SIDE * 4) as usize];
    paint_bubble(&mut buffer, SIDE, SIDE, &palette(), art, bars, mark);
    buffer
}

/// `paint_bars` with an all-zero meter: face/ring/art plus `mark` per `paint_bubble`'s rule
/// (drawn on `BubbleArt::None` or when playback).
fn paint(art: BubbleArt<'_>, mark: BubbleMark) -> Vec<u8> {
    paint_bars(art, [0.0; BUBBLE_BARS], mark)
}

/// Read one pixel of a `SIDE`-stride premultiplied BGRA buffer as `[B, G, R, A]`.
fn pixel(buffer: &[u8], x: u32, y: u32) -> [u8; 4] {
    let index = (y as usize * SIDE as usize + x as usize) * 4;
    [
        buffer[index],
        buffer[index + 1],
        buffer[index + 2],
        buffer[index + 3],
    ]
}

/// Distance from pixel `(x, y)` centre to the bubble centre `(SIDE/2, SIDE/2)` (only valid for
/// `SIDE × SIDE` fixtures).
fn distance(x: u32, y: u32) -> f32 {
    let centre = SIDE as f32 / 2.0;
    let dx = x as f32 + 0.5 - centre;
    let dy = y as f32 + 0.5 - centre;
    (dx * dx + dy * dy).sqrt()
}

/// A `SIDE × SIDE` BGRA picture filled with one colour.
fn solid(bgra: [u8; 4]) -> Vec<u8> {
    let mut picture = Vec::with_capacity((SIDE * SIDE * 4) as usize);
    for _ in 0..SIDE * SIDE {
        picture.extend_from_slice(&bgra);
    }
    picture
}

/// `palette().foreground` in buffer BGRA order at full alpha (what a fully covered mark pixel
/// would be; Play/Pause marks use `MARK_OPACITY`, so their real pixels differ from this).
fn glyph() -> [u8; 4] {
    let colour = palette().foreground;
    [colour[2], colour[1], colour[0], 255]
}

/// `palette().background` in buffer BGRA order at full alpha (the bare face colour).
fn face() -> [u8; 4] {
    let colour = palette().background;
    [colour[2], colour[1], colour[0], 255]
}

/// Composite a premultiplied BGRA bubble over an opaque `backdrop` (as the desktop shows it):
/// `out.rgb = src.rgb + backdrop * (255 - src.a) / 255`, `out.a = 255`.
fn over(buffer: &[u8], width: u32, height: u32, backdrop: [u8; 3]) -> Vec<u8> {
    let mut out = vec![255u8; (width * height * 4) as usize];
    for (pixel, source) in out.as_chunks_mut::<4>().0.iter_mut().zip(buffer.chunks(4)) {
        let alpha = source[3] as u32;
        for channel in 0..3 {
            pixel[channel] =
                (source[channel] as u32 + backdrop[channel] as u32 * (255 - alpha) / 255) as u8;
        }
    }
    out
}

/// Visual dump (not asserted): seven collapse-bubble faces side by side at 96 and 192 DPI over a
/// mid-grey desktop, written as PNGs under `scratch("bubble-faces")` plus an x4 zoom at 96 DPI.
/// Faces, left to right: (1) bare face + Play, (2) bare face + Pause, (3) bare face + Page,
/// (4) bare face + Picture dot, (5) bare face + band meter + Play,
/// (6) picture + `BUBBLE_OVER_FRAME` + Play, (7) picture + Picture dot.
/// WHY visual: whether the curves read as circles cannot be asserted per-pixel.
#[test]
fn draws_the_bubbles_faces() {
    let dir = scratch("bubble-faces");
    let backdrop = [128u8, 128, 128];

    for (dpi, tag) in [(96u32, "96dpi"), (192u32, "192dpi")] {
        // Real painted side at this DPI: `logical_px(dpi, PIN_BUBBLE_PIXELS)` (= 44 * dpi / 96);
        // `render_pin_bubble` also clamps it to >= 16 and <= window size.
        let side = (44.0 * dpi as f32 / 96.0).round() as u32;
        // `side × side` BGRA test picture: B = column shade, G = shade - 128, R = 128, A = 255
        // (gradient across columns so scaling/sampling losses are visible).
        let picture = (0..side * side)
            .flat_map(|index| {
                let shade = ((index % side) * 255 / side) as u8;
                [shade, shade.wrapping_sub(128), 128, 255]
            })
            .collect::<Vec<u8>>();

        let faces = [
            (BubbleArt::None, peak_bars(0.0, 0.0), BubbleMark::Play),
            (BubbleArt::None, [0.0; BUBBLE_BARS], BubbleMark::Pause),
            (BubbleArt::None, [0.0; BUBBLE_BARS], BubbleMark::Page),
            (BubbleArt::None, [0.0; BUBBLE_BARS], BubbleMark::Picture),
            (
                BubbleArt::None,
                // Seven band levels rising then falling across the row (sound meter + Play).
                [0.2, 0.45, 0.8, 1.0, 0.7, 0.4, 0.15],
                BubbleMark::Play,
            ),
            (
                BubbleArt::Picture {
                    pixels: &picture,
                    width: side,
                    height: side,
                    ring: None,
                },
                BUBBLE_OVER_FRAME,
                BubbleMark::Play,
            ),
            (
                BubbleArt::Picture {
                    pixels: &picture,
                    width: side,
                    height: side,
                    ring: None,
                },
                [0.0; BUBBLE_BARS],
                BubbleMark::Picture,
            ),
        ];

        let width = side * faces.len() as u32;
        let mut strip = image_buffer(width, side);
        for (cell, (art, bars, mark)) in faces.into_iter().enumerate() {
            let mut buffer = image_buffer(side, side);
            paint_bubble(&mut buffer, side, side, &palette(), art, bars, mark);
            let painted = over(&buffer, side, side, backdrop);
            blit_cell(&mut strip, width, side, &painted, side, cell as u32 * side);
        }

        let path = dir.join(format!("bubbles-{tag}.png"));
        write_png(path.clone(), &strip, width, side);
        println!("{}", path.display());

        // x4 nearest zoom of the 96 DPI strip (44 px circles) for edge review.
        if dpi == 96 {
            let (large, wide, tall) = zoom(&strip, width, side, 4);
            let path = dir.join(format!("bubbles-{tag}-x4.png"));
            write_png(path.clone(), &large, wide, tall);
            println!("{}", path.display());
        }
    }
}

#[test]
fn the_face_and_the_ring_meet_at_a_ramp_rather_than_a_step() {
    // Bare face (`BubbleArt::None`): ring = accent, face = background; the boundary is a circle
    // with a 1px ramp, so at least one pixel between pure face and pure ring is a blend.
    let painted = paint(BubbleArt::None, BubbleMark::Play);
    let face = face();
    let ring = [
        palette().accent[2],
        palette().accent[1],
        palette().accent[0],
        255,
    ];

    // Scan outward along the middle row (y = SIDE/2) from centre to right edge; the Play mark
    // stays inside the face and does not reach the ring on this row.
    let row = SIDE / 2;
    let colours = (SIDE / 2..SIDE)
        .map(|x| pixel(&painted, x, row))
        .collect::<Vec<_>>();
    let last_face = colours
        .iter()
        .rposition(|&colour| colour == face)
        .expect("the face is drawn");
    let first_ring = colours
        .iter()
        .position(|&colour| colour == ring)
        .expect("the ring is drawn");

    assert!(
        first_ring > last_face + 1,
        "the face runs to {last_face} and the ring starts at {first_ring} with nothing between \
         them: a pixel on the edge of either is both of them in the shares the circle leaves"
    );
}

#[test]
fn the_pictures_round_edge_is_a_ramp_rather_than_a_cut() {
    // Picture `halves` (top half `upper`, bottom half `lower`) inside Picture art: the face is cut
    // to the inner circle, so between pure picture and pure ring there is at least one blended
    // pixel.
    let upper = [10, 200, 30, 255];
    let lower = [242, 40, 100, 255];
    let mut halves = Vec::with_capacity((SIDE * SIDE * 4) as usize);
    for row in 0..SIDE {
        let band = if row < SIDE / 2 { upper } else { lower };
        for _ in 0..SIDE {
            halves.extend_from_slice(&band);
        }
    }

    let mean = average_color(&halves).expect("a picture of two colours has a mean");
    let ring = [mean[2], mean[1], mean[0], 255];
    let picture = upper;
    let painted = paint(
        BubbleArt::Picture {
            pixels: &halves,
            width: SIDE,
            height: SIDE,
            ring: None,
        },
        BubbleMark::Page,
    );

    // Scan row y = SIDE/4 (upper half: `upper` colour) from centre to edge; ring = mean of
    // both halves from `average_color`.
    let row = SIDE / 4;
    let colours = (SIDE / 2..SIDE)
        .map(|x| pixel(&painted, x, row))
        .collect::<Vec<_>>();
    let last_picture = colours
        .iter()
        .rposition(|&colour| colour == picture)
        .expect("the picture is drawn");
    let first_ring = colours
        .iter()
        .position(|&colour| colour == ring)
        .expect("the ring is drawn");

    assert!(
        first_ring > last_picture + 1,
        "the picture runs to {last_picture} and the ring starts at {first_ring} with nothing \
         between them: the circle the picture is cut to passes between the two"
    );
}

#[test]
fn a_picture_finer_than_the_bubble_is_averaged_rather_than_sampled() {
    // Checkerboard picture at the same `SIDE` as the bubble: the face maps a square onto the inner
    // circle (`sample_picture`), so bilinear sampling produces grey blends; nearest-neighbour would
    // leave only pure black/white.
    let mut checkerboard = Vec::with_capacity((SIDE * SIDE * 4) as usize);
    let ink = [[255u8, 255, 255, 255], [0, 0, 0, 255]];
    for y in 0..SIDE {
        for x in 0..SIDE {
            checkerboard.extend_from_slice(&ink[((x + y) % 2) as usize]);
        }
    }

    let painted = paint(
        BubbleArt::Picture {
            pixels: &checkerboard,
            width: SIDE,
            height: SIDE,
            ring: None,
        },
        BubbleMark::Page,
    );

    // Interior only (`distance <= SIDE/2 - 6`, inside the ring and the antialiased face edge):
    // count pixels that are neither pure white nor pure black.
    let mut between = 0;
    for y in 0..SIDE {
        for x in 0..SIDE {
            if distance(x, y) > SIDE as f32 / 2.0 - 6.0 {
                continue;
            }
            if !matches!(pixel(&painted, x, y), [255, 255, 255, 255] | [0, 0, 0, 255]) {
                between += 1;
            }
        }
    }

    assert!(
        between > 100,
        "{between} pixels of the face are neither of the two colours the picture is made of: a \
         picture shown smaller than it was drawn is the average of what it covers"
    );
}

#[test]
fn the_marks_slanted_edge_is_a_share_of_the_ink_rather_than_all_of_it() {
    // Play triangle: `fill_triangle` gives its slanted edge sub-pixel coverage, so pixels along
    // the edge carry a partial share of the ink (`MARK_OPACITY` foreground over face), not just
    // full ink or pure face.
    let painted = paint(BubbleArt::None, BubbleMark::Play);
    let face = face();
    // Reference full-coverage ink pixel: (SIDE/2, SIDE/2 - 3) lies inside the triangle.
    let solid = pixel(&painted, SIDE / 2, SIDE / 2 - 3);
    assert_ne!(solid, face, "the ink of the mark is drawn");

    // Ink share from the blue channel (index 0): `(pixel - face) / (solid - face)`.
    let share =
        |pixel: [u8; 4]| (pixel[0] as f32 - face[0] as f32) / (solid[0] as f32 - face[0] as f32);

    let mut partial = 0;
    let mut rows = Vec::new();
    for y in SIDE / 2 - 8..=SIDE / 2 + 8 {
        for x in SIDE / 2 - 12..=SIDE / 2 + 12 {
            let pixel = pixel(&painted, x, y);
            if pixel == face || pixel == solid {
                continue;
            }

            let carried = share(pixel);
            if (0.02..0.98).contains(&carried) {
                partial += 1;
                if !rows.contains(&y) {
                    rows.push(y);
                }
            }
        }
    }

    assert!(
        partial > 20,
        "only {partial} pixels of the triangle carry a part of the ink rather than all of it: a \
         pixel the edge crosses holds the area of the triangle that is in it"
    );
    assert!(
        rows.len() > 8,
        "the pixels carrying part of the ink are on {} rows out of the {} the triangle is drawn \
         across, which is an edge rounded off rather than drawn",
        rows.len(),
        SIDE / 2 + 8 - (SIDE / 2 - 8) + 1
    );
}

#[test]
fn a_picture_gives_the_ring_its_own_average_colour() {
    // Picture art with `ring: None`: ring colour = `average_color(picture)` (RGB), not accent; a
    // one-colour picture gives its own colour, two-colour halves give their true mean.
    let colour = [10, 200, 30, 255];
    let picture = solid(colour);
    let painted = paint(
        BubbleArt::Picture {
            pixels: &picture,
            width: SIDE,
            height: SIDE,
            ring: None,
        },
        BubbleMark::Picture,
    );

    // `average_color` returns RGB order: BGRA input [10, 200, 30] (B, G, R) -> [30, 200, 10].
    assert_eq!(
        average_color(&picture),
        Some([colour[2], colour[1], colour[0]])
    );

    // A few px in from the right edge (`SIDE - 3`) is inside the ring band at full coverage, so
    // it is the ring colour exactly; the centre is the picture itself.
    assert_eq!(pixel(&painted, SIDE - 3, SIDE / 2), colour);
    assert_ne!(pixel(&painted, SIDE - 3, SIDE / 2), face());
    assert_eq!(pixel(&painted, SIDE / 2, SIDE / 2), colour);

    // Two-colour picture (top = `colour`, bottom = [242, 40, 100, 255]): the ring pixel at
    // (SIDE - 3, SIDE/2) lies in the bottom half yet equals the mean of both halves, proving a
    // whole-picture average rather than a local colour.
    let mut halves = Vec::with_capacity((SIDE * SIDE * 4) as usize);
    for row in 0..SIDE {
        let band = if row < SIDE / 2 {
            colour
        } else {
            [242, 40, 100, 255]
        };
        for _ in 0..SIDE {
            halves.extend_from_slice(&band);
        }
    }

    let mean = average_color(&halves).expect("a picture of two colours has a mean");
    let painted = paint(
        BubbleArt::Picture {
            pixels: &halves,
            width: SIDE,
            height: SIDE,
            ring: None,
        },
        BubbleMark::Picture,
    );

    assert_eq!(
        pixel(&painted, SIDE - 3, SIDE / 2),
        [mean[2], mean[1], mean[0], 255]
    );
    assert_ne!(mean, [colour[2], colour[1], colour[0]]);
    assert_ne!(mean, [100, 40, 242]);
}

#[test]
fn a_pictures_ring_is_the_colour_the_caller_gives_where_one_is_given() {
    // `BubbleArt::Picture { ring: Some(rgb) }` overrides the ring colour:
    // `src/ui/preview_window/pin_bubble.rs::bubble_art` passes the still's `average_color` for live
    // film frames (`bubble_stream::latest_frame`) so the ring does not change per frame; `None`
    // uses the picture's own average.
    let colour = [10, 200, 30, 255];
    let given = [12u8, 34, 56];
    let picture = solid(colour);
    let painted = |ring| {
        paint(
            BubbleArt::Picture {
                pixels: &picture,
                width: SIDE,
                height: SIDE,
                ring,
            },
            BubbleMark::Picture,
        )
    };

    // (SIDE - 3, SIDE/2) is the ring; (SIDE/2, SIDE/2) is the picture. Check both for None and
    // Some(given).
    assert_eq!(
        pixel(&painted(None), SIDE - 3, SIDE / 2),
        colour,
        "a picture with no colour given is ringed in its own"
    );
    assert_eq!(
        pixel(&painted(Some(given)), SIDE - 3, SIDE / 2),
        [given[2], given[1], given[0], 255],
        "and one given a colour is ringed in it, which is what the still of a live picture is for"
    );
    assert_eq!(
        pixel(&painted(Some(given)), SIDE / 2, SIDE / 2),
        colour,
        "while the picture inside the ring is the picture either way"
    );
}

#[test]
fn the_average_of_a_picture_is_the_average_of_what_is_drawn_in_it() {
    // One transparent pixel among opaque ones: alpha-0 is skipped, not averaged as black
    // (`average_color`); 4096 pixels => step 1, so the first pixel is always visited.
    let opaque = [40, 80, 120, 255];
    let mut picture = solid(opaque);
    picture[..4].copy_from_slice(&[255, 255, 255, 0]);

    assert_eq!(average_color(&picture), Some([120, 80, 40]));

    // Fully transparent picture and empty buffer both return None (caller uses `palette.accent`).
    let clear = vec![0u8; 4 * 4];
    assert_eq!(average_color(&clear), None);
    assert_eq!(average_color(&[]), None);
}

#[test]
fn the_bars_of_a_sound_are_drawn_inside_the_circle() {
    // Bars must stay inside the bubble: behind it is the desktop. `quiet` (all-zero bars) vs `loud`
    // (same art/mark Pause): differing pixels are bar ink or the translucent Pause mark over bars;
    // every differing pixel must lie within `circle` (`radius = SIDE/2 - 1`).
    let quiet = paint_bars(BubbleArt::None, [0.0; BUBBLE_BARS], BubbleMark::Pause);
    let loud = paint_bars(
        BubbleArt::None,
        [0.35, 0.6, 0.85, 1.0, 0.9, 0.55, 0.2],
        BubbleMark::Pause,
    );

    // Bubble radius = `SIDE / 2.0 - 1.0` (`paint_bubble`); `draw_histogram` clips bar pixels to
    // `inner` = radius - ring_thickness, strictly inside this bound.
    let circle = SIDE as f32 / 2.0 - 1.0;
    let mut drawn = 0;

    for y in 0..SIDE {
        for x in 0..SIDE {
            if pixel(&loud, x, y) == pixel(&quiet, x, y) {
                continue;
            }

            drawn += 1;
            assert!(
                distance(x, y) <= circle,
                "the bars reached {x},{y}, which is outside the circle"
            );
        }
    }

    // Guard against a vacuous pass: `loud` must differ from `quiet` somewhere.
    assert!(drawn > 0, "the bars were not drawn at all");
}

#[test]
fn a_band_is_drawn_where_it_stands_and_as_tall_as_it_is_loud() {
    // Band order and level scale: band 0 draws left of centre, band `BUBBLE_BARS - 1` right of
    // centre, and a higher level draws more ink (taller bar).
    let one = |band: usize, level: f32| {
        let mut bars = [0.0; BUBBLE_BARS];
        bars[band] = level;
        bars
    };

    // Baseline `none` has zero bars; every other paint uses the same art/mark, so pixels differing
    // from `none` are bar ink (and the translucent Play mark over bars).
    let none = paint(BubbleArt::None, BubbleMark::Play);
    let columns = |painted: &Vec<u8>| {
        (0..SIDE)
            .filter(|x| (0..SIDE).any(|y| pixel(painted, *x, y) != pixel(&none, *x, y)))
            .collect::<Vec<u32>>()
    };
    let ink = |painted: &Vec<u8>| {
        let mut count = 0;
        for x in 0..SIDE {
            for y in 0..SIDE {
                if pixel(painted, x, y) != pixel(&none, x, y) {
                    count += 1;
                }
            }
        }
        count
    };
    let bars_of = |bars: [f32; BUBBLE_BARS]| paint_bars(BubbleArt::None, bars, BubbleMark::Play);

    let lowest = columns(&bars_of(one(0, 1.0)));
    let highest = columns(&bars_of(one(BUBBLE_BARS - 1, 1.0)));

    assert!(
        !lowest.is_empty() && lowest.iter().all(|x| *x < SIDE / 2),
        "the lowest band was not the bar on the left: {lowest:?}"
    );
    assert!(
        !highest.is_empty() && highest.iter().all(|x| *x > SIDE / 2),
        "the highest band was not the bar on the right: {highest:?}"
    );

    // A quieter band is a shorter bar, read as the ink it carries: the same columns, fewer rows of
    // them.
    assert!(
        ink(&bars_of(one(0, 1.0))) > ink(&bars_of(one(0, 0.4))),
        "a louder band was not drawn as a taller bar"
    );
}

#[test]
fn the_bars_over_a_frame_are_the_themes_ink_and_not_the_frames_own_colour() {
    // Bars over frame art use `palette.accent` (same as the picture-less ring), not the
    // picture-derived ring: over a flat-colour frame the ring equals the frame colour, so bars in
    // the ring colour would be invisible.
    let flat = [10u8, 200, 20, 255]
        .iter()
        .cycle()
        .take(SIDE as usize * SIDE as usize * 4)
        .copied()
        .collect::<Vec<u8>>();
    let art = || BubbleArt::Picture {
        pixels: &flat,
        width: SIDE,
        height: SIDE,
        ring: None,
    };

    // Both paints use mark Picture (accent dot drawn after bars); every differing pixel is bar ink
    // or the dot over it, and reads pure accent in `with`.
    let without = paint(art(), BubbleMark::Picture);
    let with = paint_bars(art(), [1.0; BUBBLE_BARS], BubbleMark::Picture);

    let differing = (0..SIDE)
        .flat_map(|x| (0..SIDE).map(move |y| (x, y)))
        .filter(|(x, y)| pixel(&with, *x, *y) != pixel(&without, *x, *y))
        .collect::<Vec<(u32, u32)>>();

    assert!(
        !differing.is_empty(),
        "the bars over a frame were not drawn at all, so they are the frame's own colour"
    );

    // Buffer is premultiplied BGRA and `palette.accent` is RGB, so the expected pixel is
    // `[accent[2], accent[1], accent[0], 255]`.
    let accent = palette().accent;
    for (x, y) in differing {
        assert_eq!(
            pixel(&with, x, y),
            [accent[2], accent[1], accent[0], 255],
            "the bar at {x},{y} is not the theme's own ink"
        );
    }
}

#[test]
fn the_row_a_mixer_peak_is_drawn_as_is_a_wave_and_not_a_block() {
    // `peak_bars` fallback (no process loopback): level 1.0 at phase 0.7 yields bars in 0..=1, at
    // least one > 0, min/max spread > 0.1 (a wave, not a block), and a 0.5 level peaks lower.
    let bars = peak_bars(1.0, 0.7);

    assert!(
        bars.iter().all(|bar| (0.0..=1.0).contains(bar)),
        "a bar of a peak is out of the range a bar is drawn over: {bars:?}"
    );
    assert!(
        bars.iter().any(|bar| *bar > 0.0),
        "a peak at the top of the scale drew no bars at all"
    );

    let loudest = bars.iter().cloned().fold(f32::MIN, f32::max);
    let quietest = bars.iter().cloned().fold(f32::MAX, f32::min);
    assert!(
        loudest - quietest > 0.1,
        "the row of a peak is a block rather than a wave: {bars:?}"
    );

    let quieter = peak_bars(0.5, 0.7).into_iter().fold(f32::MIN, f32::max);
    assert!(quieter < loudest, "a quieter peak drew a taller bar");
}

#[test]
fn a_playing_file_and_a_paused_one_are_two_different_marks() {
    // Play vs Pause on a bare face along the middle row: Play covers centre with 0.8-opacity
    // foreground (neither face nor full-opacity glyph); Pause leaves centre as the face in the gap.
    let playing = paint(BubbleArt::None, BubbleMark::Play);
    let paused = paint(BubbleArt::None, BubbleMark::Pause);

    let row = |buffer: &Vec<u8>| {
        (0..SIDE)
            .map(|x| pixel(buffer, x, SIDE / 2))
            .collect::<Vec<_>>()
    };

    assert_ne!(row(&playing), row(&paused));

    let middle = (SIDE / 2) as usize;
    // Centre pixel: Play = foreground at `MARK_OPACITY` over face (not face, not full glyph);
    // Pause = face (the gap between its two bars).
    assert_ne!(row(&playing)[middle], face());
    assert_ne!(row(&playing)[middle], glyph());
    assert_eq!(row(&paused)[middle], face());
}

#[test]
fn a_mark_goes_over_a_picture_only_where_the_picture_can_be_playing() {
    // Over Picture art only playback marks draw (`BubbleMark::is_playback`): Page/Picture leave
    // the picture untouched; Play/Pause add the dark scrim disc + glyph.
    let colour = [200, 40, 60, 255];
    let picture = solid(colour);
    let painted = |mark: BubbleMark| {
        paint(
            BubbleArt::Picture {
                pixels: &picture,
                width: SIDE,
                height: SIDE,
                ring: None,
            },
            mark,
        )
    };

    let middle = (SIDE / 2, SIDE / 2);
    for mark in [BubbleMark::Page, BubbleMark::Picture] {
        // Centre pixel stays the raw picture colour (no glyph, no scrim).
        assert_eq!(pixel(&painted(mark), middle.0, middle.1), colour);
    }

    for mark in [BubbleMark::Play, BubbleMark::Pause] {
        assert_ne!(pixel(&painted(mark), middle.0, middle.1), colour);
    }
}

/// A panel-sized tooltip surface paints byte-identical output to a window-sized one.
/// `paint_tooltip` subtracts `TooltipText::origin` when drawing into the surface and adds it back
/// in `composite_text_into`; `src/ui/preview_window/paint.rs::paint_pin_tooltip` passes a
/// panel-sized surface with `origin = (panel.left, panel.top)`. Reference: window-sized surface
/// with `origin = (0, 0)`.
#[test]
fn a_panel_sized_surface_paints_the_same_tooltip_as_a_whole_window_one() {
    let (width, height) = (320i32, 160i32);
    let palette = palette();
    let text = "Open With Photoshop";
    let dpi = 96;
    let measure_surface = DibSurface::create(1, 1).expect("a surface");
    let text_width = measure_caption_text(&measure_surface, text, dpi);
    assert!(text_width > 0, "the name has a width");

    let anchor = RECT {
        left: 180,
        top: 4,
        right: 204,
        bottom: 28,
    };
    let panel = tooltip_layout(width, height, 28, anchor, text_width, dpi).expect("a panel");

    let full_surface = DibSurface::create(width as u32, height as u32).expect("a surface");
    let mut full = vec![0u8; (width * height * 4) as usize];
    paint_tooltip(
        &mut full,
        width,
        &palette,
        panel,
        TooltipText {
            text,
            width: text_width,
            surface: &full_surface,
            origin: (0, 0),
        },
        1.0,
    );

    let panel_surface = DibSurface::create(
        (panel.right - panel.left) as u32,
        (panel.bottom - panel.top) as u32,
    )
    .expect("a surface");
    let mut sized = vec![0u8; (width * height * 4) as usize];
    paint_tooltip(
        &mut sized,
        width,
        &palette,
        panel,
        TooltipText {
            text,
            width: text_width,
            surface: &panel_surface,
            origin: (panel.left, panel.top),
        },
        1.0,
    );

    assert_eq!(
        sized, full,
        "the panel-sized surface paints the same name as the whole window's"
    );
}
