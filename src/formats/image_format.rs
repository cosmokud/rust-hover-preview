//! What a picture's own header says about its samples: how many bits each one carries and what
//! each pixel is made of.
//!
//! It is read out of the front of the file the metadata reader already holds — the same window
//! the EXIF parse works on — so the caption's verbose facts about a picture cost nothing past the
//! read a preview of it already made. Nothing is decoded, and a container whose header this
//! module has no walk for answers nothing rather than a guess: a format is left out rather than
//! named wrong.

/// The bit depth and pixel format a picture's front declares, as one label a caption reads —
/// `8-bit RGBA`, `16-bit RGB`, `8-bit Indexed`, `8-bit Gray` — or nothing where the front names
/// no format this module knows.
pub(crate) fn pixel_format(front: &[u8]) -> Option<String> {
    if is_png(front) {
        png(front)
    } else if is_jpeg(front) {
        jpeg(front)
    } else if is_gif(front) {
        Some("8-bit Indexed".to_string())
    } else if is_bmp(front) {
        bmp(front)
    } else if is_webp(front) {
        webp(front)
    } else if is_tiff(front) {
        tiff(front)
    } else {
        None
    }
}

fn is_png(front: &[u8]) -> bool {
    front.starts_with(&[0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A])
}

/// A PNG's `IHDR`: the bit depth and colour type of every sample, which the chunk writes in the
/// first twenty-six bytes of the file.
fn png(front: &[u8]) -> Option<String> {
    if front.len() < 26 || &front[12..16] != b"IHDR" {
        return None;
    }
    let depth = front[24];
    let colour = match front[25] {
        0 => "Gray",
        2 => "RGB",
        3 => "Indexed",
        4 => "Gray+Alpha",
        6 => "RGBA",
        _ => return None,
    };
    Some(format!("{depth}-bit {colour}"))
}

fn is_jpeg(front: &[u8]) -> bool {
    front.starts_with(&[0xFF, 0xD8])
}

/// A JPEG's start-of-frame marker, walked through the segment chain: the precision byte is the
/// sample depth and the component count says what a pixel is made of.
fn jpeg(front: &[u8]) -> Option<String> {
    let mut at = 2usize;
    while at + 4 <= front.len() {
        if front[at] != 0xFF {
            return None;
        }
        // Marker bytes may be padded with further `FF`s, which are skipped the way a decoder skips
        // them.
        let mut marker = front[at + 1];
        let mut marker_at = at + 1;
        while marker == 0xFF && marker_at + 1 < front.len() {
            marker_at += 1;
            marker = front[marker_at];
        }
        // Start of scan: the frame header would have come before it.
        if marker == 0xDA || marker == 0xD9 {
            return None;
        }
        // Standalone markers carry no length.
        if (0xD0..=0xD7).contains(&marker) || marker == 0x01 {
            at = marker_at + 1;
            continue;
        }
        let length = u16::from_be_bytes([front[marker_at + 1], front[marker_at + 2]]) as usize;
        if length < 2 {
            return None;
        }
        let frame = matches!(
            marker,
            0xC0 | 0xC1
                | 0xC2
                | 0xC3
                | 0xC5
                | 0xC6
                | 0xC7
                | 0xC9
                | 0xCA
                | 0xCB
                | 0xCD
                | 0xCE
                | 0xCF
        );
        if frame {
            if marker_at + 9 >= front.len() {
                return None;
            }
            let precision = front[marker_at + 3];
            let components = front[marker_at + 8];
            let colour = match components {
                1 => "Gray",
                3 => "RGB",
                4 => "CMYK",
                _ => return None,
            };
            return Some(format!("{precision}-bit {colour}"));
        }
        at = marker_at + 1 + length;
    }
    None
}

fn is_gif(front: &[u8]) -> bool {
    front.starts_with(b"GIF87a") || front.starts_with(b"GIF89a")
}

fn is_bmp(front: &[u8]) -> bool {
    front.starts_with(b"BM")
}

/// A BMP's `BITMAPINFOHEADER`: the bits a pixel carries, which is all the depth the format has.
fn bmp(front: &[u8]) -> Option<String> {
    if front.len() < 30 {
        return None;
    }
    let bits = u16::from_le_bytes([front[28], front[29]]);
    let label = match bits {
        32 => "8-bit RGBA",
        24 => "8-bit RGB",
        8 => "8-bit Indexed",
        4 => "4-bit Indexed",
        1 => "1-bit Indexed",
        _ => return None,
    };
    Some(label.to_string())
}

fn is_webp(front: &[u8]) -> bool {
    front.len() >= 16 && &front[0..4] == b"RIFF" && &front[8..12] == b"WEBP"
}

/// A WebP's chunk: the lossless form states whether an alpha channel is used in its own header
/// word, the extended form in its flags byte, and the lossy form carries neither.
fn webp(front: &[u8]) -> Option<String> {
    let chunk = &front[12..16];
    let alpha = match chunk {
        b"VP8X" => front.get(20).is_some_and(|flags| flags & 0x10 != 0),
        b"VP8L" => {
            front.len() >= 25 && {
                let word = u32::from_le_bytes([front[21], front[22], front[23], front[24]]);
                (word >> 28) & 1 == 1
            }
        }
        b"VP8 " => false,
        _ => return None,
    };
    Some(if alpha { "8-bit RGBA" } else { "8-bit RGB" }.to_string())
}

fn is_tiff(front: &[u8]) -> bool {
    front.len() >= 8 && (front.starts_with(b"II*\0") || front.starts_with(b"MM\0*"))
}

/// A TIFF's first IFD — which is also where many camera raw formats keep the same three tags:
/// the bits a sample carries, how many samples a pixel has and what colour space they are in.
fn tiff(front: &[u8]) -> Option<String> {
    let little = front.starts_with(b"II");
    let read_u16 = |at: usize| -> Option<u16> {
        let bytes = front.get(at..at + 2)?;
        Some(if little {
            u16::from_le_bytes([bytes[0], bytes[1]])
        } else {
            u16::from_be_bytes([bytes[0], bytes[1]])
        })
    };
    let read_u32 = |at: usize| -> Option<u32> {
        let bytes = front.get(at..at + 4)?;
        Some(if little {
            u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])
        } else {
            u32::from_be_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])
        })
    };

    let ifd = read_u32(4)? as usize;
    let count = read_u16(ifd)? as usize;
    let mut bits: Option<u16> = None;
    let mut samples: Option<u16> = None;
    let mut photometric: Option<u16> = None;

    for index in 0..count {
        let entry = ifd.checked_add(2)?.checked_add(index.checked_mul(12)?)?;
        let tag = read_u16(entry)?;
        let kind = read_u16(entry + 2)?;
        let number = read_u32(entry + 4)?;
        let value_at = |slot: usize| -> Option<u16> {
            // A SHORT fits in the entry's own four-byte value field; anything wider lives at the
            // offset the entry names.
            if kind == 3 && number == 1 {
                read_u16(entry + 8 + slot)
            } else if kind == 3 {
                read_u16(read_u32(entry + 8)? as usize + slot)
            } else if kind == 4 {
                read_u32(read_u32(entry + 8)? as usize)?.try_into().ok()
            } else {
                None
            }
        };
        match tag {
            258 => bits = value_at(0),
            277 => samples = value_at(0),
            262 => photometric = value_at(0),
            _ => {}
        }
    }

    let bits = bits?;
    let samples = samples?;
    let colour = match (samples, photometric) {
        (1, _) => "Gray",
        (2, _) => "Gray+Alpha",
        (3, _) => "RGB",
        (4, Some(5)) => "CMYK",
        (4, _) => "RGBA",
        _ => return None,
    };
    Some(format!("{bits}-bit {colour}"))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn png_front(depth: u8, colour: u8) -> Vec<u8> {
        let mut bytes = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
        bytes.extend_from_slice(&[0, 0, 0, 13]);
        bytes.extend_from_slice(b"IHDR");
        bytes.extend_from_slice(&[0, 0, 0, 1, 0, 0, 0, 1, depth, colour, 0, 0, 0]);
        bytes
    }

    #[test]
    fn a_png_names_its_depth_and_colour_type() {
        assert_eq!(
            pixel_format(&png_front(8, 6)).as_deref(),
            Some("8-bit RGBA")
        );
        assert_eq!(
            pixel_format(&png_front(16, 2)).as_deref(),
            Some("16-bit RGB")
        );
        assert_eq!(
            pixel_format(&png_front(8, 3)).as_deref(),
            Some("8-bit Indexed")
        );
    }

    #[test]
    fn a_jpeg_names_the_precision_and_components_of_its_frame() {
        let mut bytes = vec![0xFF, 0xD8];
        // An APP0 segment ahead of the frame, the way a JPEG carries one.
        bytes.extend_from_slice(&[0xFF, 0xE0, 0x00, 0x06, 0x00, 0x00, 0x00, 0x00]);
        bytes.extend_from_slice(&[0xFF, 0xC0, 0x00, 0x0B, 8, 0, 1, 0, 1, 3]);
        bytes.extend_from_slice(&[1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0]);
        assert_eq!(pixel_format(&bytes).as_deref(), Some("8-bit RGB"));
    }

    #[test]
    fn a_tiff_reads_the_tags_of_its_first_ifd() {
        let mut bytes = b"II*\0".to_vec();
        bytes.extend_from_slice(&8u32.to_le_bytes());
        bytes.extend_from_slice(&3u16.to_le_bytes());
        // BitsPerSample = 16, SamplesPerPixel = 3, PhotometricInterpretation = 2.
        for (tag, value) in [(258u16, 16u16), (277, 3), (262, 2)] {
            bytes.extend_from_slice(&tag.to_le_bytes());
            bytes.extend_from_slice(&3u16.to_le_bytes());
            bytes.extend_from_slice(&1u32.to_le_bytes());
            bytes.extend_from_slice(&value.to_le_bytes());
            bytes.extend_from_slice(&[0, 0]);
        }
        bytes.extend_from_slice(&0u32.to_le_bytes());
        assert_eq!(pixel_format(&bytes).as_deref(), Some("16-bit RGB"));
    }

    #[test]
    fn a_format_with_no_walk_answers_nothing_rather_than_a_guess() {
        assert_eq!(pixel_format(b"not a picture at all"), None);
        assert_eq!(pixel_format(&[0x89, b'P', b'N', b'G']), None);
    }
}
