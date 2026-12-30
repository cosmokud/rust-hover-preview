//! Still WebP decoded by bundled libwebp: the fallback reader for a machine whose
//! Windows has no WebP codec installed.
//!
//! ORDER: the Windows codec is asked first (`src/readers/wic_image.rs::decode`); only
//! when Windows has no WebP Image Extension (Windows 11 ships it; Windows 10 usually
//! needs the Store package) does `src/ui/preview_window/load.rs::picture_from_codec`
//! fall through `dds_image` to `webp_image::decode`. libwebp is already linked for the
//! animated WebP in `src/ui/preview_window/animated.rs::load_animated_webp`
//! (`webp-animation` crate; `Cargo.toml` notes one libwebp C library in the graph).
//!
//! `decode` asks libwebp to scale while decoding straight into a caller-owned BGRA frame
//! (`use_scaling = 1`, `MODE_BGRA`) at the layout's `width` × `height`, so the normal
//! picture path's orientation + Triangle resample + BGRA conversion
//! (`src/ui/preview_window/load.rs::sized_picture` ->
//! `src/ui/preview_window/picture_resize.rs::resize_picture_oriented_to_bgra`) is skipped.
//!
//! CONTRACT: `read` validates the 12-byte RIFF/WEBP header before reading the file whole
//! under `decode_budget_bytes()` (`src/config/config/defaults.rs::read_within_budget`);
//! `decode` then rejects the file's own frame via `frame_bytes_within_budget(source_w,
//! source_h, 4)` before allocating the target buffer. Non-WebP, unreadable, over-budget
//! file or undecodable frame -> `None` (no preview); `dimensions` still reports the header
//! size when the file fits the budget even if its frame exceeds it.

use crate::config::config::{frame_bytes_within_budget, read_within_budget};
use libwebp_sys::{
    WebPDecode, WebPDecoderConfig, WebPGetInfo, WebPInitDecoderConfig, WebPRGBABuffer, MODE_BGRA,
    VP8_STATUS_OK,
};
use std::io::Read;
use std::path::Path;

/// Still WebP's own stored size `(width, height)` from its header (`WebPGetInfo`).
/// Reads the file under `decode_budget_bytes()` via `read`; `None` for a non-WebP, an
/// unreadable/over-budget file, or a header libwebp rejects.
pub fn dimensions(path: &Path) -> Option<(u32, u32)> {
    dimensions_of(&read(path)?)
}

/// Decode `path` into exactly `width` × `height` BGRA, top-down, 4 bytes/pixel.
/// CONTRACT: `width == 0 || height == 0` -> `None`; file's own frame must pass
/// `frame_bytes_within_budget(source_width, source_height, 4)`; returns `Some` only when
/// `WebPDecode` returns `VP8_STATUS_OK`. Caller dims are the layout box (small, so
/// `width * 4` and the dims fit `i32` in the libwebp buffer descriptor).
pub fn decode(path: &Path, width: u32, height: u32) -> Option<Vec<u8>> {
    if width == 0 || height == 0 {
        return None;
    }

    let bytes = read(path)?;
    let (source_width, source_height) = dimensions_of(&bytes)?;

    // Budget check on the file's own frame (4 B/px) before the target buffer is
    // allocated; asked of the file's shape, not the preview's (the layout picks that).
    frame_bytes_within_budget(source_width, source_height, 4)?;

    let stride = (width as usize).checked_mul(4)?;
    let mut pixels = vec![0u8; stride.checked_mul(height as usize)?];

    // External-memory decode: libwebp writes scaled BGRA straight into `pixels` (no
    // libwebp-owned output buffer to copy out of).
    // SAFETY: `WebPDecoderConfig` is a C POD struct (ints/pointers/union), so all-zero is a
    // valid value; `WebPInitDecoderConfig` fills defaults and returns 0 on ABI mismatch.
    let mut config: WebPDecoderConfig = unsafe { std::mem::zeroed() };
    if unsafe { WebPInitDecoderConfig(&mut config) } == 0 {
        return None;
    }

    config.output.colorspace = MODE_BGRA;
    config.output.is_external_memory = 1;
    config.options.use_scaling = 1;
    config.options.scaled_width = width as i32;
    config.options.scaled_height = height as i32;
    config.output.u.RGBA = WebPRGBABuffer {
        rgba: pixels.as_mut_ptr(),
        stride: stride as i32,
        size: pixels.len(),
    };

    // SAFETY: `bytes` is a live slice; `config` was initialized by `WebPInitDecoderConfig`;
    // `config.output.u.RGBA` points into `pixels` for `pixels.len()` bytes with row stride
    // `stride`; `pixels` outlives the call and libwebp writes only within its `size`.
    let status = unsafe { WebPDecode(bytes.as_ptr(), bytes.len(), &mut config) };

    (status == VP8_STATUS_OK).then_some(pixels)
}

/// Raw file bytes when `path` starts with the 12-byte RIFF/WEBP header.
/// CONTRACT: reads exactly the 12-byte header first (`RIFF` at `0..4`, `WEBP` at `8..12`;
/// the little-endian RIFF size at `4..8` is not validated); short/unreadable/non-WebP ->
/// `None` without reading further. Then `read_within_budget(path)` caps the whole-file
/// read at `decode_budget_bytes()`, like `src/ui/preview_window/animated.rs` does for
/// animated WebP.
fn read(path: &Path) -> Option<Vec<u8>> {
    let mut head = [0u8; 12];
    std::fs::File::open(path).ok()?.read_exact(&mut head).ok()?;

    if &head[0..4] != b"RIFF" || &head[8..12] != b"WEBP" {
        return None;
    }

    read_within_budget(path)
}

/// `(width, height)` from `WebPGetInfo`; `None` when libwebp rejects the header or
/// reports a zero dimension (same failure answer as a file that will not decode).
fn dimensions_of(bytes: &[u8]) -> Option<(u32, u32)> {
    let (mut width, mut height) = (0i32, 0i32);
    let read = unsafe { WebPGetInfo(bytes.as_ptr(), bytes.len(), &mut width, &mut height) };

    (read != 0 && width > 0 && height > 0).then_some((width as u32, height as u32))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Signature decides, not extension: PNG bytes named `.webp`, `RIFF` + non-`WEBP`
    /// (WAVE) bytes and a missing file all yield `None` for both `dimensions` and `decode`.
    #[test]
    fn a_file_that_is_not_a_webp_is_no_picture() {
        let folder = std::env::temp_dir().join("rust-hover-preview-webp-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let png_named_webp = folder.join("actually-a-png.webp");
        std::fs::write(
            &png_named_webp,
            b"\x89PNG\r\n\x1a\n this is not a WebP at all",
        )
        .expect("a written file");

        let riff_but_not_webp = folder.join("riff-of-something-else.webp");
        let mut bytes = b"RIFF".to_vec();
        bytes.extend_from_slice(&[0, 0, 0, 0]);
        bytes.extend_from_slice(b"WAVEfmt ");

        std::fs::write(&riff_but_not_webp, &bytes).expect("a written file");

        for path in [
            &png_named_webp,
            &riff_but_not_webp,
            &folder.join("missing.webp"),
        ] {
            assert_eq!(dimensions(path), None, "{path:?}");
            assert_eq!(decode(path, 16, 16), None, "{path:?}");
        }
    }
}
