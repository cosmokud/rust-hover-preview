//! WMF/EMF metafile preview: GDI `PlayEnhMetaFile` replays the records into this app's own
//! DIB surface; no decoder is carried.
//!
//! Records are data handed to the OS drawing layer, not code: `PlayEnhMetaFile` draws them
//! into a memory DC holding a top-down 32-bit DIB section (`Surface`), mapped into the
//! preview's target `RECT`. The replay is therefore at the preview's box, never at a canvas
//! size the file names.
//!
//! INVARIANT: a metafile carries no alpha. Each frame is played twice, over black (0x00)
//! and over white (0xff); `recover` derives coverage from the difference and un-mixes the
//! colour from the white-page play, yielding straight-alpha BGRA for the preview compositor.
//!
//! An `.eps` keeps an embedded metafile preview of the same records;
//! `src/readers/eps_image.rs` hands those bytes to `records_dimensions`/`draw_records`
//! rather than to a file path.

use crate::config::config::read_within_budget;
use std::path::Path;
use std::ptr;
use windows::Win32::Foundation::RECT;
use windows::Win32::Graphics::Gdi::{
    CreateCompatibleDC, CreateDIBSection, DeleteDC, DeleteEnhMetaFile, DeleteObject,
    GetEnhMetaFileHeader, PlayEnhMetaFile, SelectObject, SetBkMode, SetEnhMetaFileBits, BITMAPINFO,
    BITMAPINFOHEADER, BI_RGB, DIB_RGB_COLORS, ENHMETAHEADER, HENHMETAFILE, HGDIOBJ, MM_ANISOTROPIC,
    TRANSPARENT,
};
use windows::Win32::System::DataExchange::{SetWinMetaFileBits, METAFILEPICT};

/// `METAHEADER`/placeable (Aldus) header key at byte offset 0 of an old-style WMF.
/// GOTCHA: the placeable header is the only size declaration a `.wmf` carries; without it
/// `measure` falls back to `Drawing::bounds` (bounds computed by the drawing layer).
const PLACEABLE_KEY: u32 = 0x9AC6_CDD7;
/// UNIT: bytes; full placeable header length (key, bbox, twips-per-inch, checksum).
const PLACEABLE_BYTES: usize = 22;
/// UNIT: twips per inch assumed when the placeable header's `inch` field is 0.
const DEFAULT_TWIPS: u32 = 1440;
/// UNIT: DIPs per inch (96); preview sizes and every dimension in this module are in DIPs.
const DIP_DPI: u32 = 96;
/// UNIT: bytes; minimum length `is_enhanced` requires (88 = `ENHMETAHEADER` through
/// `szlMillimeters`) before reading `iType` (offset 0) and `dSignature` (offset 40).
const ENHANCED_HEADER: usize = 88;

/// Whether `path` has a `.wmf` or `.emf` extension, ASCII case-insensitive.
pub fn is_metafile_name(path: &Path) -> bool {
    path.extension()
        .and_then(|ext| ext.to_str())
        .map(|ext| ext.eq_ignore_ascii_case("wmf") || ext.eq_ignore_ascii_case("emf"))
        .unwrap_or(false)
}

/// Drawing size in DIPs of metafile records already in memory (where an `.eps` keeps them).
/// XREF: `src/readers/eps_image.rs::dimensions`.
pub fn records_dimensions(records: &[u8]) -> Option<(u32, u32)> {
    measure(records)
}

/// Whether unlabelled `records` (e.g. an EPS preview) open as a WMF or EMF metafile.
///
/// CONTRACT: true for an enhanced metafile (`is_enhanced`), a placeable WMF header
/// (`Placeable::read`), or a bare WMF `METAHEADER` shape below.
pub fn is_metafile_records(records: &[u8]) -> bool {
    if is_enhanced(records) {
        return true;
    }
    if Placeable::read(records).is_some() {
        return true;
    }

    // CONTRACT: WMF `METAHEADER`: `mtType` 0 or 1 in bytes 0..2 and `mtHeaderSize` 9 words
    // (`0x0009`) in bytes 2..4; an image format other than WMF does not start this way.
    matches!(records.get(..4), Some([0 | 1, 0x00, 0x09, 0x00]))
}

/// Drawing size in DIPs from the file bytes: placeable header first, else EMF bounds.
pub fn dimensions(path: &Path) -> Option<(u32, u32)> {
    let bytes = read_within_budget(path)?;

    measure(&bytes)
}

/// Decode the drawing into a `width` x `height` frame: straight-alpha BGRA, top-down, `width *
/// height * 4` bytes, alpha = coverage recovered by the two plays (`recover`).
/// CONTRACT: `None` for a zero dimension, over the decode budget, or an unopenable metafile.
pub fn decode(path: &Path, width: u32, height: u32) -> Option<Vec<u8>> {
    let bytes = read_within_budget(path)?;

    draw_records(&bytes, width, height)
}

/// Decode metafile records already in memory (an `.eps` preview) into a `width` x `height`
/// frame; same contract as `decode`.
pub fn draw_records(records: &[u8], width: u32, height: u32) -> Option<Vec<u8>> {
    if width == 0 || height == 0 {
        return None;
    }
    metafile_frame_within_budget(width, height, crate::config::config::decode_budget_bytes())?;

    let drawing = Drawing::open(records)?;

    drawing.play(width, height)
}

/// Budget check for `draw_records`: peak allocation for `play` is 2 DIB sections (dark +
/// light) + 1 output BGRA `Vec<u8>` = 12 B/px.
/// UNIT: bytes; returns the checked byte count, or `None` when it exceeds `budget` (or does not
/// fit `usize`).
fn metafile_frame_within_budget(width: u32, height: u32, budget: u64) -> Option<usize> {
    let bytes = u64::from(width)
        .checked_mul(u64::from(height))?
        .checked_mul(12)?;
    (bytes <= budget).then_some(usize::try_from(bytes).ok()?)
}

/// Drawing size in DIPs from metafile bytes: placeable header (`Placeable::size`) when
/// present; otherwise open via `Drawing` and read `ENHMETAHEADER::rclBounds`
/// (`Drawing::bounds`).
fn measure(records: &[u8]) -> Option<(u32, u32)> {
    if let Some(placeable) = Placeable::read(records) {
        return Some(placeable.size());
    }

    let drawing = Drawing::open(records)?;
    drawing.bounds()
}

/// Decoded placeable WMF header: drawing bounds in the writer's own units, and units per inch
/// (`twips`; `DEFAULT_TWIPS` when the header's `inch` field is 0).
#[derive(Clone, Copy)]
struct Placeable {
    width: i32,
    height: i32,
    twips: u32,
}

impl Placeable {
    fn read(records: &[u8]) -> Option<Self> {
        let header = records.get(..PLACEABLE_BYTES)?;
        if u32::from_le_bytes([header[0], header[1], header[2], header[3]]) != PLACEABLE_KEY {
            return None;
        }

        let corner = |at: usize| i16::from_le_bytes([header[at], header[at + 1]]) as i32;
        let twips = u32::from_le_bytes([header[14], header[15], header[16], header[17]]);

        Some(Self {
            width: (corner(10) - corner(6)).abs().max(1),
            height: (corner(12) - corner(8)).abs().max(1),
            twips: if twips == 0 { DEFAULT_TWIPS } else { twips },
        })
    }

    /// Bounds converted to DIPs: `units * DIP_DPI / twips`, integer truncation, minimum 1.
    fn size(&self) -> (u32, u32) {
        let to_pixels =
            |units: i32| (units as i64 * DIP_DPI as i64 / self.twips.max(1) as i64).max(1) as u32;

        (to_pixels(self.width), to_pixels(self.height))
    }
}

/// An opened drawing handle (`HENHMETAFILE`), owned until dropped.
///
/// `open` wraps enhanced bytes with `SetEnhMetaFileBits`; old-style WMF is converted to EMF
/// by `SetWinMetaFileBits`, which also computes bounds when no placeable header declared
/// them. A placeable header is stripped before conversion; its declared bounds are passed as
/// the `METAFILEPICT` mapping (`MM_ANISOTROPIC`).
struct Drawing {
    handle: HENHMETAFILE,
}

impl Drawing {
    fn open(records: &[u8]) -> Option<Self> {
        let placeable = Placeable::read(records);

        let handle = if is_enhanced(records) {
            unsafe { SetEnhMetaFileBits(records) }
        } else {
            // GOTCHA: only the bytes after the 22-byte placeable header are metafile bits;
            // the header's bbox becomes the METAFILEPICT extents (writer units, anisotropic).
            let mapping = placeable.map(|placeable| METAFILEPICT {
                mm: MM_ANISOTROPIC.0,
                xExt: placeable.width,
                yExt: placeable.height,
                ..Default::default()
            });
            let records = match placeable {
                Some(_) => records.get(PLACEABLE_BYTES..)?,
                None => records,
            };

            unsafe { SetWinMetaFileBits(records, None, mapping.as_ref().map(|m| m as *const _)) }
        };

        if handle.0.is_null() {
            return None;
        }

        Some(Self { handle })
    }

    /// Bounds from `ENHMETAHEADER::rclBounds`; used when no placeable header was read.
    /// UNIT: `rclBounds` is inclusive right/bottom in reference-device units;
    /// `bounds_from_rect` adds +1 per axis. `None` when `GetEnhMetaFileHeader` returns 0.
    fn bounds(&self) -> Option<(u32, u32)> {
        let mut header = ENHMETAHEADER::default();
        let size = unsafe {
            GetEnhMetaFileHeader(
                self.handle,
                std::mem::size_of::<ENHMETAHEADER>() as u32,
                Some(&mut header),
            )
        };

        if size == 0 {
            return None;
        }

        bounds_from_rect(
            header.rclBounds.left,
            header.rclBounds.top,
            header.rclBounds.right,
            header.rclBounds.bottom,
        )
    }

    /// Play the drawing into two washed surfaces (0x00 black, 0xff white) and run `recover`.
    fn play(&self, width: u32, height: u32) -> Option<Vec<u8>> {
        let dark = Surface::create(width, height, 0x00)?;
        let light = Surface::create(width, height, 0xff)?;

        dark.play(self.handle);
        light.play(self.handle);

        Some(recover(dark.pixels(), light.pixels()))
    }
}

impl Drop for Drawing {
    fn drop(&mut self) {
        // SAFETY: `handle` is a live `HENHMETAFILE` from `open` (null rejected), deleted once here.
        unsafe {
            let _ = DeleteEnhMetaFile(self.handle);
        }
    }
}

/// Whether `records` are an enhanced metafile (EMF).
/// CONTRACT: length >= `ENHANCED_HEADER`, record type `iType == 1` (`EMR_HEADER`) at offset 0,
/// and `dSignature` at offset 40 == `" EMF"` (`0x464D_4520`, little-endian).
fn is_enhanced(records: &[u8]) -> bool {
    if records.len() < ENHANCED_HEADER {
        return false;
    }

    let word = |at: usize| {
        u32::from_le_bytes([
            records[at],
            records[at + 1],
            records[at + 2],
            records[at + 3],
        ])
    };

    word(0) == 1 && word(40) == 0x464D_4520
}

/// Recover a straight-alpha BGRA frame from the black-page (`dark`) and white-page (`light`)
/// plays.
///
/// INVARIANT: per channel coverage is `255 - (light - dark)`; `alpha` is the mean of the
/// three channels. Fully painted pixels match in both plays (`alpha` 255); unpainted pixels
/// differ by the whole page (`alpha` 0). Colour is un-mixed from the white play:
/// `(light - (255 - alpha)) * 255 / alpha` (0 when `alpha == 0`).
/// CONTRACT: both inputs are same-size BGRA slices; output is `dark.len()` bytes.
fn recover(dark: &[u8], light: &[u8]) -> Vec<u8> {
    let mut frame = Vec::with_capacity(dark.len());

    for (dark, light) in dark
        .as_chunks::<4>()
        .0
        .iter()
        .zip(light.as_chunks::<4>().0.iter())
    {
        let spread: i32 = (0..3)
            .map(|channel| 255 - (light[channel] as i32 - dark[channel] as i32))
            .sum::<i32>();
        let alpha = (spread / 3).clamp(0, 255) as u8;

        let colour = |channel: usize| -> u8 {
            if alpha == 0 {
                return 0;
            }

            let mixed = light[channel] as i32 - (255 - alpha as i32);
            (mixed * 255 / alpha as i32).clamp(0, 255) as u8
        };

        frame.extend_from_slice(&[colour(0), colour(1), colour(2), alpha]);
    }

    frame
}

/// One play surface: a memory DC with a top-down 32-bit `BI_RGB` DIB section selected.
/// UNIT: DIB memory is BGRA (B,G,R,X); `biHeight = -height` makes it top-down; `bits` points
/// to `width * height * 4` bytes owned by the DIB, valid until `Drop` deletes it.
/// INVARIANT: `bits` is non-null (checked in `create`).
struct Surface {
    dc: windows::Win32::Graphics::Gdi::HDC,
    bitmap: windows::Win32::Graphics::Gdi::HBITMAP,
    previous: HGDIOBJ,
    bits: *mut u8,
    width: u32,
    height: u32,
}

impl Surface {
    /// Create a `width` x `height` surface washed to `wash` (0x00 black, 0xff white).
    fn create(width: u32, height: u32, wash: u8) -> Option<Self> {
        let dc = unsafe { CreateCompatibleDC(None) };
        if dc.0.is_null() {
            return None;
        }

        let info = BITMAPINFO {
            bmiHeader: BITMAPINFOHEADER {
                biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
                biWidth: width as i32,
                biHeight: -(height as i32),
                biPlanes: 1,
                biBitCount: 32,
                biCompression: BI_RGB.0,
                ..Default::default()
            },
            ..Default::default()
        };

        let mut bits: *mut core::ffi::c_void = ptr::null_mut();
        let Ok(bitmap) =
            (unsafe { CreateDIBSection(dc, &info, DIB_RGB_COLORS, &mut bits, None, 0) })
        else {
            unsafe {
                let _ = DeleteDC(dc);
            }
            return None;
        };

        if bits.is_null() {
            unsafe {
                let _ = DeleteObject(bitmap);
                let _ = DeleteDC(dc);
            }
            return None;
        }

        let previous = unsafe { SelectObject(dc, bitmap) };
        let surface = Self {
            dc,
            bitmap,
            previous,
            bits: bits as *mut u8,
            width,
            height,
        };

        surface.wash(wash);

        Some(surface)
    }

    /// Fill every pixel with `[value, value, value, 0xff]` (BGRA).
    fn wash(&self, value: u8) {
        let count = self.width as usize * self.height as usize;
        // SAFETY: `bits` is non-null and owns `width * height * 4` bytes (Surface INVARIANT).
        let pixels = unsafe { std::slice::from_raw_parts_mut(self.bits, count * 4) };

        for pixel in pixels.as_chunks_mut::<4>().0 {
            pixel.copy_from_slice(&[value, value, value, 0xff]);
        }
    }

    /// Play `drawing` onto the whole surface.
    /// GOTCHA: `SetBkMode(TRANSPARENT)` stops text/hatch background fills; the target `RECT`
    /// `[0, 0, width, height]` maps the whole drawing into this box, not a corner of it.
    fn play(&self, drawing: HENHMETAFILE) {
        let target = RECT {
            left: 0,
            top: 0,
            right: self.width as i32,
            bottom: self.height as i32,
        };

        unsafe {
            let _ = SetBkMode(self.dc, TRANSPARENT);
            let _ = PlayEnhMetaFile(self.dc, drawing, &target as *const RECT);
        }
    }

    /// View the surface's raw pixels: `width * height * 4` bytes, top-down B,G,R,X.
    fn pixels(&self) -> &[u8] {
        let count = self.width as usize * self.height as usize;

        // SAFETY: `bits` is non-null and owns `width * height * 4` bytes (Surface INVARIANT).
        unsafe { std::slice::from_raw_parts(self.bits, count * 4) }
    }
}

/// EMF `rclBounds` (inclusive right/bottom) to `(width, height)`.
/// UNIT: `+1` because `rclBounds` is inclusive (Win32 `RECT` is exclusive); `i64`
/// intermediates prevent `i32` overflow on malformed `i32::MIN..=i32::MAX` bounds; rejects
/// non-positive sizes and values exceeding `u32`.
fn bounds_from_rect(left: i32, top: i32, right: i32, bottom: i32) -> Option<(u32, u32)> {
    let width = i64::from(right) - i64::from(left) + 1;
    let height = i64::from(bottom) - i64::from(top) + 1;
    if width <= 0 || height <= 0 {
        return None;
    }

    Some((u32::try_from(width).ok()?, u32::try_from(height).ok()?))
}

impl Drop for Surface {
    fn drop(&mut self) {
        // ORDER: restore the previous bitmap before deleting the DIB and the DC; a bitmap
        // selected into a DC cannot be deleted (`DeleteObject` fails).
        // SAFETY: handles came from `create`/`SelectObject` on this DC and are released once.
        unsafe {
            let _ = SelectObject(self.dc, self.previous);
            let _ = DeleteObject(self.bitmap);
            let _ = DeleteDC(self.dc);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn emf_bounds_reject_i32_overflow_and_inverted_rects() {
        assert_eq!(bounds_from_rect(0, 0, 99, 49), Some((100, 50)));
        assert_eq!(bounds_from_rect(10, 10, 9, 20), None);
        // UNIT: i32::MAX - i32::MIN + 1 == 2^32 > u32::MAX; overflows i32 if not widened.
        assert_eq!(bounds_from_rect(i32::MIN, 0, i32::MAX, 10), None);
        assert_eq!(bounds_from_rect(0, i32::MIN, 10, i32::MAX), None);
    }

    #[test]
    fn metafile_budget_accounts_for_3x_peak_allocation() {
        // UNIT: 10 * 10 * 12 = 1200 bytes (2 DIBs + 1 output Vec<u8>).
        assert_eq!(metafile_frame_within_budget(10, 10, 1200), Some(1200));
        // UNIT: 10 * 10 * 4 = 400 passes a 1x check but exceeds the 3x peak budget 1199.
        assert_eq!(metafile_frame_within_budget(10, 10, 1199), None);
        assert_eq!(
            metafile_frame_within_budget(u32::MAX, u32::MAX, u64::MAX),
            None
        );
    }
}
