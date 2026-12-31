//! GIF canvas disposal fixtures: what `GifCanvas` composites per frame and how each frame's
//! `dispose` method clears or restores the canvas for the next frame
//! (`src/ui/preview_window/pixels.rs::GifCanvas`).

use super::*;

/// Fixture palette, GIF colour indices 0..=3: black, white, red, blue.
const PALETTE: [u8; 12] = [0, 0, 0, 255, 255, 255, 255, 0, 0, 0, 0, 255];

/// Fixture pixel in `GifCanvas` order: RGBA, straight alpha, 4 bytes per pixel; `NOTHING` is
/// transparent.
const WHITE: [u8; 4] = [255, 255, 255, 255];
const RED: [u8; 4] = [255, 0, 0, 255];
const BLUE: [u8; 4] = [0, 0, 255, 255];
const NOTHING: [u8; 4] = [0, 0, 0, 0];

/// One fixture frame: square rect at `left`/`top` of size `side`, palette index `colour`, and the
/// disposal method applied after the frame is shown.
struct Painted {
    left: u16,
    top: u16,
    side: u16,
    colour: u8,
    dispose: gif::DisposalMethod,
}

/// Write a 4x4 GIF through the `gif` crate encoder: real frame records, the same input both
/// readers get (`src/ui/preview_window/animated.rs::load_animated_gif`,
/// `src/ui/preview_window/pin_index.rs::walk_animated_gif`).
fn a_gif(path: &Path, frames: &[Painted]) {
    let mut bytes = Vec::new();
    {
        let mut encoder = gif::Encoder::new(&mut bytes, 4, 4, &PALETTE).expect("a GIF encoder");
        for frame in frames {
            let pixels = vec![frame.colour; frame.side as usize * frame.side as usize];
            encoder
                .write_frame(&gif::Frame {
                    left: frame.left,
                    top: frame.top,
                    width: frame.side,
                    height: frame.side,
                    delay: 10,
                    dispose: frame.dispose,
                    buffer: std::borrow::Cow::Owned(pixels),
                    ..gif::Frame::default()
                })
                .expect("a written frame");
        }
    }

    std::fs::write(path, bytes).expect("a written GIF");
}

/// Canvas RGBA after each frame's `composite`, before its `dispose`: the order a `GifCanvas`
/// reader runs (`composite` -> snapshot -> `dispose`).
fn canvases_of(path: &Path) -> Vec<Vec<u8>> {
    let file = File::open(path).expect("a fixture file");
    let mut options = gif::DecodeOptions::new();
    options.set_color_output(gif::ColorOutput::RGBA);
    let mut decoder = options
        .read_info(BufReader::new(file))
        .expect("a readable GIF");
    let mut canvas =
        pixels::GifCanvas::new(decoder.width() as u32, decoder.height() as u32).expect("a canvas");

    let mut canvases = Vec::new();
    while let Some(frame) = decoder.read_next_frame().expect("a readable frame") {
        canvas.composite(frame);
        canvases.push(canvas.pixels().to_vec());
        canvas.dispose(frame);
    }

    canvases
}

/// Four bytes at `(x, y)` of a `width`-stride buffer: RGBA for a `GifCanvas` snapshot, BGRA for a
/// decoded `media.frames` frame (compare through `bgra`).
fn pixel(pixels: &[u8], width: u32, x: u32, y: u32) -> [u8; 4] {
    let at = ((y * width + x) * 4) as usize;

    pixels[at..at + 4].try_into().expect("four bytes")
}

/// Reorder an RGBA pixel into the BGRA `ImageFrame` order (`src/ui/preview_window/pixels.rs::rgba_to_bgra`); decoding converts
/// RGBA -> BGRA on the way to the window
/// (`src/ui/preview_window/animated.rs::decode_gif_frame_to_image`).
fn bgra(colour: &[u8; 4]) -> [u8; 4] {
    let converted = rgba_to_bgra(colour);

    [converted[0], converted[1], converted[2], converted[3]]
}

/// Per-test fixture folder under the temp dir; each test removes it at the end.
fn folder(name: &str) -> PathBuf {
    let folder = std::env::temp_dir()
        .join("rhp-gif-disposal-fixtures")
        .join(name);
    std::fs::create_dir_all(&folder).expect("a fixture folder");

    folder
}

/// `gif::DisposalMethod::Background` clears only the frame's own clamped rect to transparent; pixels
/// outside that rect keep what the previous frame left.
#[test]
fn a_frame_disposed_to_the_background_leaves_no_trail() {
    let folder = folder("background");
    let gif = folder.join("whole-then-a-corner.gif");
    a_gif(
        &gif,
        &[
            Painted {
                left: 0,
                top: 0,
                side: 4,
                colour: 1,
                dispose: gif::DisposalMethod::Background,
            },
            Painted {
                left: 3,
                top: 3,
                side: 1,
                colour: 3,
                dispose: gif::DisposalMethod::Keep,
            },
        ],
    );

    let canvases = canvases_of(&gif);
    assert_eq!(canvases.len(), 2, "both frames of the file");

    assert_eq!(
        pixel(&canvases[0], 4, 0, 0),
        WHITE,
        "the first frame is its own colour where it painted"
    );
    assert_eq!(
        pixel(&canvases[1], 0, 0, 0),
        NOTHING,
        "and the frame after it is transparent where the frame before disposed of itself: a \
         canvas that ignored the disposal would still hold that frame's white here"
    );
    assert_eq!(
        pixel(&canvases[1], 4, 3, 3),
        BLUE,
        "with the corner this frame painted in the colour its index names"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `gif::DisposalMethod::Previous` restores the canvas rect saved before the frame painted, so the
/// next frame composites over the pre-frame picture, not over the frame's paint.
#[test]
fn a_frame_disposed_to_the_previous_puts_back_the_picture_under_it() {
    let folder = folder("previous");
    let gif = folder.join("covered-and-then-a-corner.gif");
    a_gif(
        &gif,
        &[
            Painted {
                left: 0,
                top: 0,
                side: 4,
                colour: 1,
                dispose: gif::DisposalMethod::Keep,
            },
            Painted {
                left: 0,
                top: 0,
                side: 4,
                colour: 2,
                dispose: gif::DisposalMethod::Previous,
            },
            Painted {
                left: 3,
                top: 3,
                side: 1,
                colour: 3,
                dispose: gif::DisposalMethod::Keep,
            },
        ],
    );

    let canvases = canvases_of(&gif);
    assert_eq!(canvases.len(), 3, "every frame of the file");
    assert_eq!(
        pixel(&canvases[1], 4, 0, 0),
        RED,
        "the second frame is the whole canvas in its own colour"
    );
    assert_eq!(
        pixel(&canvases[2], 4, 0, 0),
        WHITE,
        "and the third is shown over the picture the second put back, rather than over the second"
    );
    assert_eq!(pixel(&canvases[2], 4, 3, 3), BLUE, "its own corner painted");

    let _ = std::fs::remove_dir_all(&folder);
}

/// `load_animated_gif` disposes every frame it composites, so the played canvas follows the
/// file's `dispose` records instead of only accumulating paint
/// (`src/ui/preview_window/animated.rs::load_animated_gif`).
#[test]
fn the_player_disposes_of_every_frame_it_composites() {
    let folder = folder("player");
    let gif = folder.join("played.gif");
    a_gif(
        &gif,
        &[
            Painted {
                left: 0,
                top: 0,
                side: 4,
                colour: 1,
                dispose: gif::DisposalMethod::Background,
            },
            Painted {
                left: 3,
                top: 3,
                side: 1,
                colour: 3,
                dispose: gif::DisposalMethod::Keep,
            },
        ],
    );

    let media = load_animated_gif(
        &gif,
        4,
        4,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        0,
    )
    .expect("a file of two frames is an animation");
    assert_eq!(media.frames.len(), 2, "both frames of the file");
    assert_eq!(
        pixel(&media.frames[0].pixels, 4, 0, 0),
        bgra(&WHITE),
        "the frame the play begins on is its own colour"
    );
    assert_eq!(
        pixel(&media.frames[1].pixels, 4, 0, 0),
        NOTHING,
        "and the one after it is transparent where the frame before disposed of itself"
    );
    assert_eq!(
        pixel(&media.frames[1].pixels, 4, 3, 3),
        bgra(&BLUE),
        "its corner"
    );

    let _ = std::fs::remove_dir_all(&folder);
}
