//! Exact play length of a raw ADTS AAC stream, counted from its frames; `None` for anything else.
//!
//! An `.aac` file is a bare sequence of ADTS frames with no length header, so both engines this
//! app plays it with (Windows media engine, FFmpeg) only estimate duration from the bit rate
//! (FFmpeg: "Estimating duration from bitrate, this may be inaccurate"): measured drift runs
//! both ways — a 24 s stream read as 26 s by FFmpeg and 25 s by the Windows engine; an hour read
//! as 66 min. The card draws its bar and clock against that number, so a short estimate shows
//! the end of the file (`2:40 / 2:40`, bar full) while sound is still playing (XREF:
//! `src/ui/preview_window/audio_engine.rs::audio_clock`,
//! `src/text/audio_preview/page.rs::fill_span`).
//!
//! CONTRACT: `duration` = frames * `SAMPLES_PER_FRAME` / header rate. Frames are counted by
//! walking headers (each gives its frame's length): one sequential read of the file, no decoder,
//! no process. A non-raw file is rejected on its first bytes (a container starts with a box such
//! as `ftyp`, not a frame), so an `.m4a` is never walked to its end.
//!
//! CONTRACT: the count is returned only where it is beyond doubt — every byte before EOF was
//! valid frames at one rate. Any byte stepped over as non-frame, any rate disagreement (the rate
//! is the unit samples are counted in; channel-layout changes are ignored), or any read error ->
//! `None` (the probe's estimate stands, as for non-raw files). A file cut off inside a frame is
//! counted for its whole frames only (offered, not withheld; at most one frame short). A trailing
//! ID3v1 tag is not part of the stream and ends the walk cleanly.

use std::fs::File;
use std::io::{BufRead, BufReader, ErrorKind, Read, Seek, SeekFrom};
use std::path::Path;

/// Sample rates (Hz) indexed by the ADTS 4-bit rate index.
/// Indices 13/14 are reserved and 15 means the rate is spelled out in the payload; the array
/// holds 13 entries, so `frame_of` rejects any header naming one of those.
const RATES: [u32; 13] = [
    96_000, 88_200, 64_000, 48_000, 44_100, 32_000, 24_000, 22_050, 16_000, 12_000, 11_025, 8_000,
    7_350,
];

/// Samples one AAC frame holds, in units of the header's rate (1024).
///
/// GOTCHA: the header's 2-bit raw-data-block (RDB) count is deliberately ignored. Both players
/// here treat a frame as one block: FFmpeg warns "More than one AAC RDB per ADTS frame is not
/// implemented" and plays the single decoded block (1024 samples, measured); the Windows engine
/// will not play a true multi-RDB stream at all. Agreeing with the players/card beats the
/// format's nominal 1024 * RDB samples.
/// shortcut: a genuine multi-RDB stream would count half length here while FFmpeg plays both
/// blocks; telling them apart needs a decode, and no real `.aac` encoder writes one (FFmpeg's
/// muxer cannot; the Windows engine refuses such files).
const SAMPLES_PER_FRAME: u64 = 1024;

/// `BufReader` capacity for the walk; >= the 13-bit ADTS max frame length (8191), so a frame's
/// whole body fits in the buffer behind the 7-byte header at its front.
const READ_BYTES: usize = 8192;

/// Size of a trailing ID3v1 tag (`TAG` magic + 125 bytes; fixed length, not part of the stream).
/// `left_from` requires exactly this many bytes left at a frame boundary, which tells a real tag
/// from a few stray bytes standing where a frame should start.
const ID3V1_BYTES: u64 = 128;

/// One parsed ADTS frame header: where the next frame starts and how much time this one holds.
struct Frame {
    /// Whole frame length from its first byte: header (7) + payload + 2 CRC bytes when present.
    length: usize,
    /// UNIT: Hz, coded rate from the header (not the probe). For SBR streams this is half the
    /// rate a player reports; it is the unit `SAMPLES_PER_FRAME` samples are counted in.
    rate: u32,
}

/// Play length in seconds of the raw ADTS AAC stream at `path`, or `None` when the file is not
/// wholly ADTS frames at one rate (containers, other sounds, damaged streams, I/O errors).
///
/// CONTRACT: a file cut off inside a frame's payload or 7-byte header is counted for its whole
/// frames only — at most one frame (1024 samples, ~23 ms at 44.1 kHz) less than a player has.
/// XREF: called by `src/ui/preview_window/audio_engine.rs::counted_length`.
pub fn duration(path: &Path) -> Option<f64> {
    let mut file = BufReader::with_capacity(READ_BYTES, File::open(path).ok()?);
    skip_id3(&mut file);

    // A raw stream starts with a frame; validating the first header before the loop rejects
    // containers (e.g. an `ftyp` box), other sounds and images at byte 0 instead of walking a
    // whole `.m4a` looking for a frame.
    let mut header = [0u8; 7];
    if !read_or_end(&mut file, &mut header)? {
        return None;
    }
    frame_of(&header)?;

    let mut body = Vec::new();
    let mut frames = 0u64;
    let mut rate = None;
    // INVARIANT: `whole` stays true only while every byte before EOF was frames at one rate and
    // reads succeed. A skipped byte, rate mismatch or read error clears it (result `None`);
    // clean EOF mid-frame or mid-header does not (a truncated file is still counted).
    let mut whole = true;

    loop {
        let Some(frame) = frame_of(&header) else {
            // Not a frame front. A trailing ID3v1 tag ends the walk only at a frame boundary with
            // nothing skipped (`whole`) and exactly `ID3V1_BYTES` left from the header's front;
            // after a skip the position is not a frame boundary and the file answers `None` anyway.
            if whole
                && &header[0..3] == b"TAG"
                && left_from(&mut file, header.len()) == Some(ID3V1_BYTES)
            {
                break;
            }

            // Step one byte and keep walking: later frames still count toward `frames`, but
            // `whole = false` makes the final result `None`.
            whole = false;
            header.copy_within(1.., 0);
            if !read_or_end(&mut file, &mut header[6..])? {
                break;
            }
            continue;
        };

        // INVARIANT: all frames must carry the same rate (the unit samples are counted in); a
        // mismatch clears `whole`.
        match rate {
            Some(rate) => whole &= rate == frame.rate,
            None => rate = Some(frame.rate),
        }

        // Body read past, not kept: only frame count and rate matter (`SAMPLES_PER_FRAME`).
        body.resize(frame.length - header.len(), 0);
        if !read_or_end(&mut file, &mut body)? {
            // EOF inside the promised frame (truncated download): stop; `whole` stays true so the
            // frames already counted are returned.
            break;
        }

        frames += 1;

        // Clean EOF ends the walk; leftover bytes too short for a header do too (cut-off header,
        // still `whole`). A read error is not EOF: clear `whole`.
        match file.fill_buf() {
            Ok([]) => break,
            Ok(_) => {}
            Err(_) => {
                whole = false;
                break;
            }
        }

        if !read_or_end(&mut file, &mut header)? {
            break;
        }
    }

    let rate = rate?;
    let seconds = frames as f64 * SAMPLES_PER_FRAME as f64 / f64::from(rate);

    (whole && frames > 0 && seconds > 0.0).then_some(seconds)
}

/// Parse the 7-byte ADTS header at `header` into a `Frame`, or `None` if these bytes cannot
/// begin a frame: bad 12-bit sync or nonzero layer, reserved rate index, length < 7.
///
/// GOTCHA: the object-type (profile) bits are deliberately not validated — every ADTS profile
/// names 1024 samples per frame and decoders read the payload's own type, so a broken encoder's
/// profile bits must not reject a file whose length can still be measured.
fn frame_of(header: &[u8; 7]) -> Option<Frame> {
    // 12-bit sync (`0xFF` + high nibble `0xF`) and layer 00; mask `0xF6` ignores the MPEG version
    // bit (bit 3) and the protection-absent bit (bit 0: CRC), neither of which affects length.
    // Object type (header[2] bits 7..6) is unread (see doc above).
    if header[0] != 0xFF || header[1] & 0xF6 != 0xF0 {
        return None;
    }

    let rate = RATES.get(usize::from((header[2] >> 2) & 0x0F)).copied()?;

    // 13-bit frame length: header (7) + payload + optional 2 CRC bytes. `< 7` would step
    // backwards and cannot be a frame.
    let length = ((usize::from(header[3]) & 0x03) << 11)
        | (usize::from(header[4]) << 3)
        | (usize::from(header[5]) >> 5);
    if length < header.len() {
        return None;
    }

    // Low 2 bits of header[6] = raw data blocks - 1; deliberately not read
    // (see `SAMPLES_PER_FRAME`).

    Some(Frame { length, rate })
}

/// Fill all of `into`.
/// CONTRACT: `Some(true)` full read; `Some(false)` unexpected EOF (caller's clean stop); `None`
/// any other read error (file not answerable).
fn read_or_end(file: &mut BufReader<File>, into: &mut [u8]) -> Option<bool> {
    match file.read_exact(into) {
        Ok(()) => Some(true),
        Err(error) if error.kind() == ErrorKind::UnexpectedEof => Some(false),
        Err(_) => None,
    }
}

/// Bytes left in the file counted from the front of the header just read:
/// `file_len - stream_position + header` (the `header` bytes were already consumed).
/// WHY: tells a trailing ID3v1 tag (exactly `ID3V1_BYTES` left) from stray junk.
fn left_from(file: &mut BufReader<File>, header: usize) -> Option<u64> {
    let at = file.stream_position().ok()?;
    let length = file.get_ref().metadata().ok()?.len();

    Some(length + header as u64 - at)
}

/// Skip a leading ID3v2 tag if present (not part of the stream; players skip it too).
/// Layout: 10-byte header (`ID3`, syncsafe size = 4 x 7-bit bytes at [6..10], footer flag 0x10
/// in [5] adds 10 bytes) + body + optional footer. Seeks back to the start if the first 10 bytes
/// are not an `ID3` header (only those 10 bytes were consumed).
fn skip_id3(file: &mut BufReader<File>) {
    let Ok(at) = file.stream_position() else {
        return;
    };

    let mut head = [0u8; 10];
    if file.read_exact(&mut head).is_err() || &head[0..3] != b"ID3" {
        // Not a tag (or < 10 bytes): restore position; `duration` rejects short files via header.
        let _ = file.seek(SeekFrom::Start(at));
        return;
    }

    let size = head[6..10]
        .iter()
        .fold(0u64, |size, byte| (size << 7) | u64::from(byte & 0x7F));
    let footer = if head[5] & 0x10 == 0 { 0 } else { 10 };

    let _ = file.seek(SeekFrom::Start(at + 10 + size + footer));
}

/// Build one synthetic ADTS frame: 7-byte header (MPEG-4, no CRC, LC profile, given rate index,
/// channel config 0), `payload` bytes of 0x5A, and `blocks` in the raw-data-block field.
/// GOTCHA: `blocks` is only what the header claims; players here ignore it (`SAMPLES_PER_FRAME`).
#[cfg(test)]
pub(crate) fn a_frame_holding(rate_index: u8, payload: usize, blocks: u8) -> Vec<u8> {
    let length = 7 + payload;

    let mut frame = vec![
        0xFF,
        0xF1, // sync high nibble, MPEG-4 (ID=0), layer 00, protection_absent=1
        0x40 | (rate_index << 2), // profile 01 (LC), rate index; channel config 0 (unread)
        ((length >> 11) as u8) & 0x03,
        (length >> 3) as u8,
        (((length & 0x07) as u8) << 5) | 0x1F, // length low 3 + fullness top 5 (all 1s)
        0xFC | (blocks - 1),                   // fullness low 6 (1s) + RDB - 1 (unread)
    ];
    frame.resize(length, 0x5A);

    frame
}

/// One-block frame (the ordinary shape); see `a_frame_holding`.
#[cfg(test)]
pub(crate) fn a_frame(rate_index: u8, payload: usize) -> Vec<u8> {
    a_frame_holding(rate_index, payload, 1)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Write `bytes` to `<temp_dir>/rust-hover-preview-aac-stream/<case>` and return the path.
    fn a_file(case: &str, bytes: &[u8]) -> std::path::PathBuf {
        let folder = std::env::temp_dir().join("rust-hover-preview-aac-stream");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let path = folder.join(case);
        std::fs::write(&path, bytes).expect("a written file");

        path
    }

    /// Minimal ID3v2 tag: 10-byte header (`ID3`, version 4, flags 0 = no footer, syncsafe size =
    /// `body`) + `body` zero bytes.
    fn a_tag(body: usize) -> Vec<u8> {
        let size = body as u32;
        let mut tag = vec![
            b'I',
            b'D',
            b'3',
            0x04,
            0x00, // the version, which nothing reads
            0x00, // the flags, which say there is no footer
            ((size >> 21) & 0x7F) as u8,
            ((size >> 14) & 0x7F) as u8,
            ((size >> 7) & 0x7F) as u8,
            (size & 0x7F) as u8,
        ];
        tag.resize(10 + body, 0x00);

        tag
    }

    /// CONTRACT: length = frames * 1024 / header rate regardless of per-frame payload size; a
    /// frame claiming 2 raw data blocks still counts as one frame (see `SAMPLES_PER_FRAME`).
    #[test]
    fn a_streams_length_is_the_frames_it_holds_counted() {
        let mut bytes = Vec::new();
        for payload in [10, 300, 7, 40] {
            bytes.extend(a_frame(4, payload));
        }
        let path = a_file("four-frames.aac", &bytes);

        assert_eq!(
            duration(&path),
            Some(4.0 * 1024.0 / 44_100.0),
            "four frames of forty-four one are four times 1024 samples of it"
        );

        // Header claims 2 raw data blocks: still 1024 samples because FFmpeg plays the single
        // decoded block and the Windows engine refuses a true multi-RDB file; counting both
        // blocks would draw the bar 1.5x too long (see `SAMPLES_PER_FRAME`).
        let claimed = a_file("two-blocks.aac", &a_frame_holding(4, 200, 2));
        assert_eq!(
            duration(&claimed),
            Some(1024.0 / 44_100.0),
            "a frame that claims two blocks is one frame's worth of samples, as it is played"
        );
    }

    /// A leading ID3v2 tag is skipped by its declared size; walking into its body would find no
    /// frames there.
    #[test]
    fn a_tag_in_front_of_a_stream_is_not_part_of_it() {
        let mut bytes = a_tag(1_000);
        for _ in 0..3 {
            bytes.extend(a_frame(3, 120)); // rate index 3 = 48000 Hz
        }
        let path = a_file("tagged.aac", &bytes);

        assert_eq!(
            duration(&path),
            Some(3.0 * 1024.0 / 48_000.0),
            "the frames behind the tag are counted and the tag is not"
        );
    }

    /// Non-raw inputs answer `None` at the first header: a container box (`ftyp`), a frame
    /// missing its front, an empty file.
    #[test]
    fn a_file_that_is_not_a_stream_of_frames_answers_nothing() {
        let container = a_file("container.m4a", b"\0\0\0\x18ftypM4A \0\0\0\0M4A mp42isom");
        assert_eq!(
            duration(&container),
            None,
            "a container's box is not the front of a frame"
        );

        let mut mid_stream = a_frame(4, 40);
        mid_stream.drain(0..3);
        assert_eq!(
            duration(&a_file("cut-front.aac", &mid_stream)),
            None,
            "a stream whose front is missing is not one to count"
        );

        assert_eq!(
            duration(&a_file("nothing.aac", b"")),
            None,
            "and an empty file holds no frames at all"
        );
    }

    /// CONTRACT: any non-frame byte between frames, or any frame at a different rate, -> `None`.
    #[test]
    fn a_stream_anything_had_to_be_stepped_over_in_answers_nothing() {
        let mut straddled = a_frame(4, 40);
        straddled.extend_from_slice(b"junk"); // junk between two frames
        straddled.extend(a_frame(4, 40));
        assert_eq!(
            duration(&a_file("straddled.aac", &straddled)),
            None,
            "a byte that is not a frame is not one to count around"
        );

        let mut disagreeing = a_frame(4, 40);
        disagreeing.extend(a_frame(3, 40)); // rate index 3 = 48000 vs 44100
        assert_eq!(
            duration(&a_file("disagreeing.aac", &disagreeing)),
            None,
            "two rates are two streams, and this is one file"
        );
    }

    /// CONTRACT: a file cut off inside a frame payload or header is counted for its whole frames
    /// — a truncated download must not fall back to the probe's estimate.
    #[test]
    fn a_stream_the_file_was_cut_off_inside_of_is_counted_for_its_frames() {
        let mut whole = a_frame(4, 40);
        whole.extend(a_frame(4, 300));

        // Cut inside the third frame's payload.
        let mut inside = whole.clone();
        inside.extend_from_slice(&a_frame(4, 500)[0..20]);
        assert_eq!(
            duration(&a_file("cut-inside.aac", &inside)),
            Some(2.0 * 1024.0 / 44_100.0),
            "the two frames the file holds are counted and the one it does not is not"
        );

        // Cut inside the third frame's header.
        let mut header_cut = whole.clone();
        header_cut.extend_from_slice(&a_frame(4, 500)[0..3]);
        assert_eq!(
            duration(&a_file("cut-header.aac", &header_cut)),
            Some(2.0 * 1024.0 / 44_100.0),
            "and a file cut inside a header holds the same two frames"
        );

        assert_eq!(
            duration(&a_file("one-frame.aac", &a_frame(4, 40))),
            Some(1024.0 / 44_100.0),
            "a file of one whole frame is a sound of one frame, not of nothing"
        );
    }

    /// Header object-type (profile) bits are ignored: every ADTS profile is 1024 samples/frame, so
    /// the frame is still measured (`frame_of`).
    #[test]
    fn a_frame_of_any_object_type_is_counted() {
        let mut bytes = Vec::new();
        for _ in 0..3 {
            let mut frame = a_frame(4, 50);
            frame[2] = (frame[2] & 0x3F) | 0xC0; // object type 3 (bits 7..6)
            bytes.extend(frame);
        }

        assert_eq!(
            duration(&a_file("odd-object-type.aac", &bytes)),
            Some(3.0 * 1024.0 / 44_100.0),
            "three frames of forty-four one are three times 1024 samples of it, whatever they name"
        );
    }

    /// A trailing ID3v1 tag (`TAG` + 125 bytes) at a frame boundary ends the walk cleanly;
    /// trailing junk that is not exactly a tag -> `None` (`left_from`).
    #[test]
    fn a_tag_written_after_a_stream_is_not_part_of_it() {
        let mut tagged = a_frame(4, 40);
        tagged.extend(a_frame(4, 40));
        tagged.extend_from_slice(b"TAG");
        tagged.resize(tagged.len() + 125, 0x00);
        assert_eq!(
            duration(&a_file("id3v1.aac", &tagged)),
            Some(2.0 * 1024.0 / 44_100.0),
            "the frames before a tag are the whole of the sound a player has of the file"
        );

        let mut not_a_tag = a_frame(4, 40);
        not_a_tag.extend(a_frame(4, 40));
        not_a_tag.extend_from_slice(b"JUNKJUNKJUNK");
        assert_eq!(
            duration(&a_file("not-a-tag.aac", &not_a_tag)),
            None,
            "a run of bytes that is not a whole tag is a stream this refuses"
        );
    }

    /// A CRC-protected frame is counted like any other; its 2 CRC bytes sit inside the frame's
    /// own length field, which is what the walk skips by.
    #[test]
    fn a_frame_with_a_crc_is_counted_like_any_other() {
        let mut frame = a_frame(4, 50);
        frame[1] = 0xF0; // protection_absent=0: 2 CRC bytes inside the frame length
        let mut bytes = frame.clone();
        bytes.extend(a_frame(4, 50));

        assert_eq!(
            duration(&a_file("crc.aac", &bytes)),
            Some(2.0 * 1024.0 / 44_100.0),
            "two frames, one of them with a CRC, are two frames' worth of samples"
        );
    }
}
