//! Container-walk tests for `src/formats/animation_frames.rs`: minimal GIF/APNG/WebP byte
//! fixtures and `FrameTimeline` share/index behavior.

use super::*;

/// GIF89a header + 2x2 logical screen descriptor carrying `packed` + global colour table when
/// bit 7 is set.
fn gif_head(packed: u8) -> Vec<u8> {
    let mut bytes = b"GIF89a".to_vec();
    bytes.extend_from_slice(&[0x02, 0x00, 0x02, 0x00]);
    bytes.push(packed);
    bytes.extend_from_slice(&[0x00, 0x00]);
    if packed & 0x80 != 0 {
        bytes.extend_from_slice(&vec![0u8; colour_table_bytes(packed)]);
    }
    bytes
}

/// One GIF image descriptor (0x2C, 2x2, origin 0,0) + LZW min code size 2 + empty sub-block
/// terminator; optional local colour table when `with_local_table`.
fn gif_frame(with_local_table: bool) -> Vec<u8> {
    let packed = if with_local_table { 0x81 } else { 0x00 };
    let mut bytes = vec![0x2C, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x02, 0x00, packed];
    if with_local_table {
        bytes.extend_from_slice(&vec![0u8; colour_table_bytes(packed)]);
    }
    bytes.extend_from_slice(&[0x02, 0x00]);
    bytes
}

/// GIF graphic control extension (`0x21 0xF9`, block size 4) with delay in hundredths.
fn gif_delay(hundredths: u16) -> Vec<u8> {
    vec![
        0x21,
        0xF9,
        0x04,
        0x00,
        (hundredths & 0xFF) as u8,
        (hundredths >> 8) as u8,
        0x00,
        0x00,
    ]
}

/// PNG signature + IHDR (2x2, 8-bit RGBA) + `acTL` declaring `frames` (the walk does not read
/// `acTL`).
fn apng_head(frames: u32) -> Vec<u8> {
    let mut bytes = PNG_SIGNATURE.to_vec();
    bytes.extend_from_slice(&13u32.to_be_bytes());
    bytes.extend_from_slice(b"IHDR");
    bytes.extend_from_slice(&[0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x02]);
    bytes.extend_from_slice(&[0x08, 0x06, 0x00, 0x00, 0x00]);
    bytes.extend_from_slice(&[0u8; 4]);
    bytes.extend_from_slice(&8u32.to_be_bytes());
    bytes.extend_from_slice(b"acTL");
    bytes.extend_from_slice(&frames.to_be_bytes());
    bytes.extend_from_slice(&[0u8; 4]);
    bytes.extend_from_slice(&[0u8; 4]);
    bytes
}

/// APNG `fcTL` chunk: 26-byte body (20 zero bytes, delay_num/delay_den BE, dispose/blend 0) + zero
/// CRC.
fn apng_frame_control(numerator: u16, denominator: u16) -> Vec<u8> {
    let mut body = vec![0u8; 20];
    body.extend_from_slice(&numerator.to_be_bytes());
    body.extend_from_slice(&denominator.to_be_bytes());
    // The dispose and blend operations that close the frame's own control chunk.
    body.extend_from_slice(&[0u8; 2]);
    let mut bytes = 26u32.to_be_bytes().to_vec();
    bytes.extend_from_slice(b"fcTL");
    bytes.extend_from_slice(&body);
    bytes.extend_from_slice(&[0u8; 4]);
    bytes
}

/// RIFF/WEBP container wrapping chunks (4-byte fourcc, u32 LE length, payload, pad byte when
/// odd).
fn webp_with(chunks: &[(&[u8; 4], Vec<u8>)]) -> Vec<u8> {
    let mut body = b"WEBP".to_vec();
    for (kind, body_bytes) in chunks {
        body.extend_from_slice(&kind[..]);
        body.extend_from_slice(&(body_bytes.len() as u32).to_le_bytes());
        body.extend_from_slice(body_bytes);
        if body_bytes.len() % 2 != 0 {
            body.push(0);
        }
    }
    let mut bytes = b"RIFF".to_vec();
    bytes.extend_from_slice(&(body.len() as u32).to_le_bytes());
    bytes.extend_from_slice(&body);
    bytes
}

/// `ANMF` payload: 16-byte header with 24-bit LE duration at offset 12 + 3 zero bytes; 19 bytes
/// total.
fn webp_frame(milliseconds: u32) -> Vec<u8> {
    let mut body = vec![0u8; 12];
    body.extend_from_slice(&milliseconds.to_le_bytes()[..3]);
    body.extend_from_slice(&[0u8; 4]);
    body
}

/// `FrameTimeline::new` wrapper for tests.
fn timeline_of(delays: &[u32]) -> FrameTimeline {
    FrameTimeline::new(delays.to_vec())
}

#[test]
fn a_gif_reports_every_frame_and_the_delay_it_holds() {
    let mut bytes = gif_head(0x81);
    bytes.extend(gif_delay(10));
    bytes.extend(gif_frame(false));
    bytes.extend(gif_delay(20));
    bytes.extend(gif_frame(true));
    bytes.push(0x3B);

    let timeline = FrameTimeline::new(gif_delays(&bytes).expect("a walkable GIF"));
    assert_eq!(timeline.frames(), 2, "two descriptors are two frames");
    assert!(
        (timeline.seconds() - 0.3).abs() < 0.001,
        "ten hundredths and twenty of them, and not the frames' own count: {}",
        timeline.seconds()
    );
}

#[test]
fn a_frame_the_file_holds_long_is_the_one_a_late_share_lands_on() {
    let timeline = timeline_of(&[100, 100, 2000]);

    assert_eq!(timeline.frames(), 3);
    assert_eq!(
        timeline.index_at_share(0.0),
        0,
        "the start of the bar is the first frame"
    );
    assert_eq!(
        timeline.index_at_share(1.0),
        2,
        "and the end of it is the last"
    );
    // Share maps to file time, not frame count: 50% of the 2.2 s run is 1.1 s, inside the
    // 2000 ms last frame (starts 0 / 100 / 200 ms).
    assert_eq!(timeline.index_at_seconds(0.05), 0);
    assert_eq!(timeline.index_at_seconds(0.15), 1);
    assert_eq!(timeline.index_at_seconds(1.0), 2);
    assert_eq!(
        timeline.index_at_share(0.5),
        2,
        "the frame holding the back half of the file is the one a hand halfway along \
         the bar lands on"
    );
}

#[test]
fn a_share_past_the_end_is_the_last_frame_rather_a_frame_that_is_not_there() {
    let timeline = timeline_of(&[50, 50]);

    assert_eq!(timeline.index_at_share(1.4), 1);
    assert_eq!(timeline.index_at_share(-0.2), 0);
    assert_eq!(timeline.index_at_seconds(9.0), 1);
}

#[test]
fn the_rate_is_the_files_own_pace() {
    let timeline = timeline_of(&[100, 100, 100, 100, 100, 100, 100, 100, 100, 100]);

    assert!(
        (timeline.rate() - 10.0).abs() < 0.001,
        "ten frames of a tenth of a second each is ten a second: {}",
        timeline.rate()
    );
}

#[test]
fn an_animated_webp_reports_the_durations_its_frame_chunks_carry() {
    let bytes = webp_with(&[
        (b"VP8X", vec![0u8; 10]),
        (b"ANIM", vec![0u8; 6]),
        (b"ANMF", webp_frame(40)),
        (b"ANMF", webp_frame(60)),
    ]);

    assert!(
        (timeline_of(&webp_delays(&bytes).expect("a walkable WebP")).seconds() - 0.1).abs() < 0.001,
        "forty and sixty milliseconds is a tenth of a second"
    );
    assert_eq!(webp_delays(&bytes).expect("walked").len(), 2);
}

#[test]
fn an_apng_reports_the_delays_its_frame_controls_carry() {
    let mut bytes = apng_head(2);
    bytes.extend(apng_frame_control(1, 10));
    bytes.extend(apng_frame_control(3, 100));
    bytes.extend_from_slice(&[0u8; 8]);
    bytes.extend_from_slice(b"IEND");
    bytes.extend_from_slice(&[0u8; 4]);

    let delays = apng_delays(&bytes).expect("a walkable APNG");
    assert_eq!(delays, vec![100, 30], "a tenth and three hundredths");
    assert!(
        (timeline_of(&delays).seconds() - 0.13).abs() < 0.001,
        "and the whole of them is a hundred and thirty milliseconds"
    );
}

#[test]
fn a_container_that_runs_out_mid_block_answers_nothing_rather_half_a_timeline() {
    let mut gif = gif_head(0x81);
    gif.extend(gif_delay(10));
    // Descriptor declares a 768-byte local colour table (packed 0x87) with no bytes behind it:
    // the walk runs past EOF and returns None rather than a partial timeline.
    gif.extend_from_slice(&[0x2C, 0x00, 0x00, 0x00, 0x00, 0x03, 0x00, 0x02, 0x00, 0x87]);
    assert_eq!(
        gif_delays(&gif),
        None,
        "a block the file does not hold is not a frame it plays"
    );
}

#[test]
fn a_still_picture_has_no_timeline_at_all() {
    let plain = webp_with(&[(b"VP8 ", vec![0u8; 8])]);

    // The walk itself answers `Some(vec![])` for a still WebP (no `ANMF`); `read_timeline`
    // turns an empty delay list into `None`.
    assert_eq!(
        webp_delays(&plain),
        Some(Vec::new()),
        "no frame chunks, and no frames to drag a bar across"
    );
    // Empty timeline: 0 frames, `rate()` fallback 1.0 (not infinity).
    assert!(
        timeline_of(&[]).frames() == 0 && timeline_of(&[]).rate() <= 1.0,
        "and a timeline of nothing is not a rate of infinity"
    );
}
