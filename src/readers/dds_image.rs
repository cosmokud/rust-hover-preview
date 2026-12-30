//! DDS texture reader: uncompressed/masked and DXGI sample layouts plus the block formats the
//! Windows WIC DDS codec refuses (BC4, BC5, BC6H, BC7), decoded through `src/readers/bcn.rs`.
//!
//! Container shapes (`DDS_HEADER` at offset 0, optional `DX10` extended header):
//! - Classic header (`HEADER_BYTES` = 128: 4-byte magic + 124-byte `DDS_HEADER`): fourCC block
//!   formats (`DXT1`/`DXT2`/`DXT3`, `DXT4`/`DXT5`, `ATI1`/`BC4U`, `ATI2`/`BC5U`, `BC4S`, `BC5S`),
//!   unnamed `D3DFMT_*` numbers (`numeric_picture`), or uncompressed pixels selected by `DDPF_*`
//!   flags and channel masks (`legacy_picture`).
//! - `DX10` header (adds `DX10_HEADER_BYTES` = 20): `dxgiFormat` mapped in `dx10_picture`, and
//!   `miscFlags2` alpha mode (`DDS_ALPHA_MODE_*`); `resourceDimension`, `miscFlag` and `arraySize`
//!   are ignored (first face/slice only).
//! - Block formats live in `src/readers/bcn.rs` / `src/readers/bcn/block_formats.rs`
//!   (`Blocks::decode`): BC1 (8-byte 4x4 block), BC2/BC3 (16-byte), BC4/BC5 signed and unsigned,
//!   BC6H (UF16/SF16 light), BC7 (16 bytes per 4x4 block). A block format is pure arithmetic on
//!   one block with no state carried between blocks.
//! - Precedence: WIC's DDS codec is asked first and decodes BC1-BC3 at the preview box
//!   (`src/readers/wic_image.rs::decode`, wired in `src/ui/preview_window/load.rs::picture_from_codec`);
//!   GOTCHA: it refuses every format from BC4 on and every uncompressed layout, legacy or
//!   `DX10`, with "the image header is unrecognized" (measured), so those fall through here.
//!
//! Signed data vs signed light:
//! - `_SNORM` samples (`Snorm8`/`Snorm16`, `Blocks::Bc4Snorm`/`Bc5Snorm`) are data around zero
//!   (normal channel, height, render delta), drawn by stretching the range over the display's:
//!   `src/readers/bcn/block_formats.rs::snorm8_to_level` / `snorm16_to_level` and the signed block
//!   decoders do the remap.
//! - Signed BC6H (`Bc6hSf16`) and every float sample (`F16`, `F32`, `Rgb11_11_10`, `Rgb9e5`) are
//!   light and go through `ToneMap::encode` (`src/readers/tone_map.rs`); a value below zero lands
//!   on black rather than being stretched. UNORM/SNORM integer levels are not tone-mapped.
//! - `Rgb11_11_10` and `Rgb9e5` pack three partial floats into one word; depth formats (`40`
//!   `D32_FLOAT`, `45` `D24_UNORM_S8_UINT` / `46` `R24_UNORM_X8_TYPELESS`, `55` `D16_UNORM`) are
//!   drawn as one-channel grey (float depth as light, 16/24-bit as a level, stencil ignored)
//!   instead of refused.
//!
//! `DX10` alpha mode: only `DDS_ALPHA_MODE_OPAQUE` (3) is acted on — `decode` forces every
//! texel's alpha to 255. STRAIGHT/PREMULTIPLIED/CUSTOM are ignored; samples are composited as
//! straight alpha (`src/ui/preview_window/pixels.rs::compose_preview_row`), so a premultiplied
//! texture's colour is multiplied by alpha again when drawn.
//!
//! Read scope: first face, one mip level (`preview_level` picks the smallest held level at least
//! as large as the requested preview; a 4000-texel texture previewed 800 wide picks its third
//! level, 1/16 of the blocks). Only the 128- or 148-byte header and the chosen level's bytes are
//! read; `read_level` seeks past earlier levels and rejects on metadata length before allocating.
//!
//! Failure contract: not a DDS, unsupported fourCC/D3DFMT/masks/DXGI format, zero width/height,
//! level over `decode_budget_bytes()` (`offset + bytes`), or short read -> `None` (no preview);
//! nothing here panics.

use crate::config::config::{decode_budget_bytes, frame_bytes_within_budget};
use crate::readers::bcn::{self, Blocks, Texels};
use crate::readers::tone_map::ToneMap;
use std::fs::File;
use std::io::{Read, Seek, SeekFrom};
use std::path::Path;

/// Little-endian `DDS ` (`'D' 'D' 'S' ' '`), the 4-byte signature at file offset 0.
const MAGIC: u32 = 0x2053_4444;
/// Bytes read from offset 0 for a classic header: 4-byte magic + 124-byte `DDS_HEADER`
/// (`dwSize` at offset 4 must read 124).
const HEADER_BYTES: usize = 128;
/// Size of the `DDS_HEADER_DXT10` block after a `DX10` fourCC: `dxgiFormat` at +0 (read),
/// `resourceDimension` +4, `miscFlag` +8, `arraySize` +12 (ignored), `miscFlags2` +16 (low 3 bits
/// read as alpha mode).
const DX10_HEADER_BYTES: usize = 20;
/// `DDS_PIXELFORMAT.dwFlags` (offset 80) selectors: alpha-only, fourCC/D3DFMT number, RGB(A)
/// masks, greyscale mask.
const DDPF_ALPHA: u32 = 0x2; // alpha-only channel (DDS alpha-mask flag, not ALPHAPIXELS 0x1)
const DDPF_FOURCC: u32 = 0x4; // dwFourCC holds a fourCC or a D3DFMT number
const DDPF_RGB: u32 = 0x40; // RGB(A) channel masks
const DDPF_LUMINANCE: u32 = 0x20_000; // single luminance mask (mask[0])
/// `miscFlags2` low-3-bit `DDS_ALPHA_MODE` mask in a `DX10` header. Only `OPAQUE` (3) is acted
/// on: alpha holds nothing, so `decode` forces it to 255; modes 0,1,2,4 are ignored.
const DDS_ALPHA_MODE_MASK: u32 = 0x7;
const DDS_ALPHA_MODE_OPAQUE: u32 = 3;

/// Whether `path` has a `.dds` extension (ASCII-case-insensitive); name-based, never content.
///
/// CONTRACT: selects `MediaType::Dds` (`src/ui/preview_window/load.rs`,
/// `src/ui/preview_window/pin_install.rs`) so the preview is composited over the tray's DDS
/// `Background` choices (`src/shell/tray/ids.rs::DDS_BACKGROUND_CHOICES`: Black/White) rather
/// than the picture backdrop.
pub fn is_dds_file(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("dds"))
}

/// Texture size in pixels (`header.width`, `header.height`), header-only.
///
/// `None` (same answer as `decode`: no preview) for a non-DDS, an unreadable/short header, a
/// format or mask set no decoder here understands (`legacy_picture`, `numeric_picture`,
/// `dx10_picture`), zero dimensions, or a level size that overflows (`Picture::level_bytes`).
pub fn dimensions(path: &Path) -> Option<(u32, u32)> {
    let header = read_header(path)?;
    Some((header.width, header.height))
}

/// Decodes the texture into exactly `width` x `height` BGRA, top-down, 4 bytes per texel
/// (`width == 0 || height == 0` -> `None`).
///
/// ORDER: `read_header` -> `frame_bytes_within_budget(header.width, header.height, 4)` for the
/// full-texture frame at 4 bytes/texel -> `preview_level`/`level_at` -> `read_level` (one level, first face)
/// -> `ToneMap::current()` -> `decode_blocks`/`decode_samples` (RGBA, level-sized) -> opaque alpha
/// override -> `RgbaImage` + `src/ui/preview_window/picture_resize.rs::resize_rgba_image` when
/// level != target -> `src/ui/preview_window/pixels.rs::rgba_to_bgra_in_place`.
///
/// GOTCHA: scaling is done here because WIC refuses the formats this module decodes; the mip
/// level decoded is the smallest held level at least as large as the requested preview
/// (`preview_level`), so decode work tracks the preview box, not the texture size.
pub fn decode(path: &Path, width: u32, height: u32) -> Option<Vec<u8>> {
    if width == 0 || height == 0 {
        return None;
    }

    let header = read_header(path)?;

    // Budget check on the full-texture frame at 4 bytes/texel (`header.width * header.height *
    // 4`) before any level is read or allocated; `read_level` separately enforces `offset + bytes
    // <= decode_budget_bytes()` (`src/config/config/defaults.rs`).
    frame_bytes_within_budget(header.width, header.height, 4)?;

    // ORDER: pick the mip level for the requested preview box first, then read only that level of
    // the first face (`preview_level`, `level_at`, `read_level`).
    let (level_width, level_height, offset, level_bytes) =
        level_at(&header, preview_level(&header, width, height, path))?;
    let level = read_level(path, offset, level_bytes)?;

    // `ToneMap` is read once from config and applied only to light-holding texels: BC6H
    // (`Texels::Light`) and float/partial-float samples; integer and SNORM levels bypass it
    // (`src/readers/tone_map.rs::ToneMap::current`).
    let tone = ToneMap::current();

    let mut pixels = match header.picture {
        Picture::Blocks(blocks) => decode_blocks(blocks, &level, level_width, level_height, tone)?,
        Picture::Samples(samples) => {
            decode_samples(samples, &level, level_width, level_height, tone)?
        }
    };

    // `DDS_ALPHA_MODE_OPAQUE`: force alpha 255 on every level-sized RGBA texel before resize; all
    // other `DDS_ALPHA_MODE` values are ignored (see module docs).
    if header.opaque {
        for texel in pixels.as_chunks_mut::<4>().0 {
            texel[3] = 255;
        }
    }

    let source = image::RgbaImage::from_raw(level_width, level_height, pixels)?;
    let mut pixels = if (level_width, level_height) == (width, height) {
        source.into_raw()
    } else {
        crate::ui::preview_window::resize_rgba_image(&source, width, height).into_raw()
    };
    // Final frame byte order: BGRA, top-down, 4 bytes per texel
    // (`src/ui/preview_window/picture_resize.rs::resize_picture_to_bgra` emits the same layout).
    crate::ui::preview_window::rgba_to_bgra_in_place(&mut pixels);
    Some(pixels)
}

/// Decoded pixel source: block-compressed (`src/readers/bcn.rs`) or raw samples.
#[derive(Clone, Copy)]
enum Picture {
    Blocks(Blocks),
    Samples(Samples),
}

/// One stored sample format; `Snorm*` values are signed data around zero, not levels.
#[derive(Clone, Copy)]
enum Sample {
    U8,
    U16,
    F16,
    F32,
    /// 8-bit signed-normalized (`SNORM`) data around zero (normal channel, render delta),
    /// remapped to a display level by `bcn::snorm8_to_level`.
    Snorm8,
    /// 16-bit signed-normalized; remapped by `bcn::snorm16_to_level`.
    Snorm16,
}

impl Sample {
    fn bytes(self) -> usize {
        match self {
            Sample::U8 | Sample::Snorm8 => 1,
            Sample::U16 | Sample::F16 | Sample::Snorm16 => 2,
            Sample::F32 => 4,
        }
    }

    /// Level representing zero for a channel this format does not carry, used as blue by
    /// `Samples::RedGreen` (e.g. BC5's missing z): 0 for `U8`, `U16`, `F16`, `F32`; 128 (mid-range)
    /// for `Snorm8`, `Snorm16`, so a signed normal map is drawn over mid-grey, not black.
    fn zero_level(self) -> u8 {
        match self {
            Sample::Snorm8 | Sample::Snorm16 => 128,
            Sample::U8 | Sample::U16 | Sample::F16 | Sample::F32 => 0,
        }
    }
}

/// Storage order of a four-sample colour pixel; `colour_texel` reorders to RGBA and `decode`
/// swaps to BGRA at the end.
#[derive(Clone, Copy)]
enum Order {
    /// Stored R, G, B, A.
    Rgba,
    /// Stored B, G, R, A.
    Bgra,
    /// Stored B, G, R, X: the fourth byte is alignment, not alpha; always drawn opaque (255).
    Bgrx,
}

/// Uncompressed pixel layout as declared by legacy masks or a DXGI format number.
#[derive(Clone, Copy)]
enum Samples {
    /// Legacy-header pixel: little-endian word of `bits` (`8|16|24|32`) with channels at the
    /// positions and widths `masks` names; `bytes_per_pixel` rejects other widths.
    Masked {
        bits: u32,
        masks: [u32; 4],
        kind: MaskedKind,
    },
    /// One channel, drawn as grey (`R=G=B`, alpha 255).
    Red(Sample),
    /// Two channels in red/green order; blue is `sample.zero_level()`, alpha 255 (matches BC5).
    RedGreen(Sample),
    /// Three channels plus alpha in the given `Order` and `Sample` format.
    Colour(Order, Sample),
    /// `R10G10B10A2_UNORM`: bits 0..10 R, 10..20 G, 20..30 B (`narrow_ten`), 30..32 alpha
    /// (`0..=3 * 85` -> 0..=255).
    Rgb10a2,
    /// `R11G11B10_FLOAT`: bits 0..11 R, 11..22 G (5-bit exp + 6-bit mantissa each), 22..32 B
    /// (5-bit exp + 5-bit mantissa); decoded by `partial_float`, tone-mapped, alpha 255.
    Rgb11_11_10,
    /// `R9G9B9E5_SHAREDEXP`: bits 0..9 R, 9..18 G, 18..27 B mantissas (no implied leading 1),
    /// bits 27..32 shared exponent bias 15: channel = `mantissa * 2^(exp - 15 - 9)`;
    /// tone-mapped, alpha 255.
    Rgb9e5,
    /// `alpha: false` = B5G6R5 (bits 15..11 R, 10..5 G, 4..0 B; `bcn::wide_colour`);
    /// `alpha: true` = B5G5R5A1 (bit 15 A, 14..10 R, 9..5 G, 4..0 B; `bcn::widen_5`, alpha 255/0).
    Rgb565 { alpha: bool },
}

/// Which `DDS_PIXELFORMAT` flag chose the mask interpretation (`legacy_picture`).
#[derive(Clone, Copy)]
enum MaskedKind {
    /// `DDPF_RGB`: R/G/B from `masks[0..3]`.
    Colour,
    /// `DDPF_LUMINANCE`: `masks[0]` replicated into R/G/B.
    Luminance,
    /// `DDPF_ALPHA`: `masks[3]` only, RGB black.
    Alpha,
}

impl Samples {
    /// Bytes per pixel, or `None` for a `Masked` bit count other than 8/16/24/32 or an overflow.
    fn bytes_per_pixel(self) -> Option<usize> {
        match self {
            Samples::Masked { bits, .. } => match bits {
                8 | 16 | 24 | 32 => Some((bits / 8) as usize),
                _ => None,
            },
            Samples::Red(sample) => Some(sample.bytes()),
            Samples::RedGreen(sample) => sample.bytes().checked_mul(2),
            Samples::Colour(_, sample) => sample.bytes().checked_mul(4),
            Samples::Rgb10a2 => Some(4),
            Samples::Rgb11_11_10 => Some(4),
            Samples::Rgb9e5 => Some(4),
            Samples::Rgb565 { .. } => Some(2),
        }
    }
}

impl Picture {
    /// Byte size of one level of shape `width` x `height`: `ceil(width/4) * ceil(height/4) *
    /// block_bytes` for blocks, `width * height * bytes_per_pixel` for samples; `None` on overflow
    /// or unsupported sample width.
    fn level_bytes(self, width: u32, height: u32) -> Option<usize> {
        match self {
            Picture::Blocks(blocks) => {
                let wide = width.div_ceil(4) as usize;
                let high = height.div_ceil(4) as usize;

                wide.checked_mul(high)?.checked_mul(blocks.block_bytes())
            }
            Picture::Samples(samples) => (width as usize)
                .checked_mul(height as usize)?
                .checked_mul(samples.bytes_per_pixel()?),
        }
    }
}

/// A file's header, as far as a preview reads it.
struct Header {
    /// Level-0 dimensions in texels (`dwWidth`, `dwHeight`).
    width: u32,
    height: u32,
    picture: Picture,
    /// File offset of the first mip level of the first face (128 classic, 148 with `DX10`).
    offset: usize,
    /// Number of mip levels, level 0 included; `dwMipMapCount` clamped to
    /// `1..=floor(log2(max(width, height))) + 1` (0 or 1 -> 1).
    levels: usize,
    /// True only when a `DX10` header's `miscFlags2 & DDS_ALPHA_MODE_MASK ==
    /// DDS_ALPHA_MODE_OPAQUE`; classic headers always false.
    opaque: bool,
}

/// Reads and validates a DDS header: `HEADER_BYTES` = 128 bytes from offset 0, plus
/// `DX10_HEADER_BYTES` = 20 when fourCC is `DX10`.
///
/// `None` on open/short read, bad `MAGIC`, `dwSize` at offset 4 != 124, zero width/height,
/// unknown fourCC/D3DFMT/masks/DXGI format (`legacy_picture`, `numeric_picture`, `dx10_picture`),
/// or `Picture::level_bytes` overflow/unsupported bit count.
///
/// UNIT: little-endian file offsets: 12 height, 16 width, 28 mip count, 80 pf flags, 84 fourCC,
/// 88 RGB bit count, 92..108 masks; `DX10` extended header at 128: +0 `dxgiFormat`, +16 `miscFlags2`.
fn read_header(path: &Path) -> Option<Header> {
    let mut file = File::open(path).ok()?;

    let mut bytes = [0u8; HEADER_BYTES];
    file.read_exact(&mut bytes).ok()?;

    if u32::from_le_bytes(bytes[0..4].try_into().ok()?) != MAGIC {
        return None;
    }

    // `dwSize` at offset 4 must be 124 (`DDS_HEADER` size); otherwise this layout is unknown.
    if u32::from_le_bytes(bytes[4..8].try_into().ok()?) != 124 {
        return None;
    }

    let height = u32::from_le_bytes(bytes[12..16].try_into().ok()?);
    let width = u32::from_le_bytes(bytes[16..20].try_into().ok()?);
    if width == 0 || height == 0 {
        return None;
    }

    let flags = u32::from_le_bytes(bytes[80..84].try_into().ok()?);
    let fourcc: [u8; 4] = bytes[84..88].try_into().ok()?;
    let bits = u32::from_le_bytes(bytes[88..92].try_into().ok()?);
    let masks = [
        u32::from_le_bytes(bytes[92..96].try_into().ok()?),
        u32::from_le_bytes(bytes[96..100].try_into().ok()?),
        u32::from_le_bytes(bytes[100..104].try_into().ok()?),
        u32::from_le_bytes(bytes[104..108].try_into().ok()?),
    ];

    // Clamp `dwMipMapCount` to levels the shape can hold: halving both dimensions to 1 allows
    // floor(log2(max(w,h))) + 1 levels; a count of 0 or 1 is a file with no chain (1 level).
    let mip_count = u32::from_le_bytes(bytes[28..32].try_into().ok()?);
    let levels = mip_count.clamp(1, 32 - width.max(height).leading_zeros()) as usize;

    // `DX10` extended header: format is a DXGI number (not masks), data starts after the
    // 148-byte prefix, and `miscFlags2` is the only place alpha mode is declared;
    // `resourceDimension`, `miscFlag` and `arraySize` are ignored (first face/slice only).
    let (picture, offset, opaque) = if fourcc == *b"DX10" {
        let mut extended = [0u8; DX10_HEADER_BYTES];
        file.read_exact(&mut extended).ok()?;

        let format = u32::from_le_bytes(extended[0..4].try_into().ok()?);
        let alpha_mode =
            u32::from_le_bytes(extended[16..20].try_into().ok()?) & DDS_ALPHA_MODE_MASK;

        (
            dx10_picture(format)?,
            HEADER_BYTES + DX10_HEADER_BYTES,
            alpha_mode == DDS_ALPHA_MODE_OPAQUE,
        )
    } else {
        // Classic header: no alpha-mode field exists, so `opaque` stays false.
        (
            legacy_picture(&fourcc, flags, bits, masks)?,
            HEADER_BYTES,
            false,
        )
    };

    // Reject unsupported pixel widths and level sizes that overflow `usize` here, using the
    // same `Picture::level_bytes` arithmetic `level_at` relies on.
    picture.level_bytes(width, height)?;

    Some(Header {
        width,
        height,
        picture,
        offset,
        levels,
        opaque,
    })
}

/// Location of mip level `level` (0 = first) of the first face: `(width, height, file offset,
/// byte length)`.
///
/// Levels follow one another from `header.offset`, each halving both dimensions (`/2`, min 1);
/// the offset is the checked sum of preceding `Picture::level_bytes` sizes. `None` on overflow;
/// does not check that the level exists in the file (`preview_level`/`read_level` do).
fn level_at(header: &Header, level: usize) -> Option<(u32, u32, usize, usize)> {
    let mut width = header.width;
    let mut height = header.height;
    let mut offset = header.offset;

    for _ in 0..level {
        offset = offset.checked_add(header.picture.level_bytes(width, height)?)?;
        width = (width / 2).max(1);
        height = (height / 2).max(1);
    }

    let bytes = header.picture.level_bytes(width, height)?;

    Some((width, height, offset, bytes))
}

/// Mip level to decode for a `width` x `height` preview: the smallest level the file holds that
/// is still >= `width` and >= `height` (level 0 when none qualifies).
///
/// Starting at level 0, advances while the next level fits the target, `level_at` succeeds, and
/// `offset + bytes <= fs::metadata(path).len()` (metadata failure -> length 0 -> level 0), so a
/// declaring chain the file does not carry falls back to a level the file has. Budget is
/// enforced later by `read_level`. 0-based: a 4000-texel texture previewed 800 wide picks level 2
/// (1000 px, the third level; 1/16 of the blocks).
fn preview_level(header: &Header, width: u32, height: u32, path: &Path) -> usize {
    let length = std::fs::metadata(path).map_or(0, |meta| meta.len());
    let mut chosen = 0;

    for level in 1..header.levels {
        let Some((level_width, level_height, offset, bytes)) = level_at(header, level) else {
            break;
        };

        // Levels shrink monotonically: once a dimension is below the target, all later levels are
        // smaller still, and none can hold more detail than the preview can show.
        if level_width < width || level_height < height {
            break;
        }

        if offset as u64 + bytes as u64 > length {
            break;
        }

        chosen = level;
    }

    chosen
}

/// Maps a classic header's fourCC (when `DDPF_FOURCC` is set) or its uncompressed masks to a
/// `Picture`.
///
/// `None` if `DDPF_FOURCC` names no known fourCC/`D3DFMT` number (`numeric_picture`), no
/// `DDPF_LUMINANCE`/`DDPF_RGB`/`DDPF_ALPHA` flag is set, or the masks required by that kind are
/// zero. Kind precedence: LUMINANCE, then RGB, then ALPHA.
fn legacy_picture(fourcc: &[u8; 4], flags: u32, bits: u32, masks: [u32; 4]) -> Option<Picture> {
    if flags & DDPF_FOURCC != 0 {
        return match fourcc {
            b"DXT1" => Some(Picture::Blocks(Blocks::Bc1)),
            // DXT2/DXT3 = BC2 and DXT4/DXT5 = BC3: DXT2/DXT4 store premultiplied alpha but hold
            // the same blocks; premultiplication is not undone (see module docs on alpha mode).
            b"DXT2" | b"DXT3" => Some(Picture::Blocks(Blocks::Bc2)),
            b"DXT4" | b"DXT5" => Some(Picture::Blocks(Blocks::Bc3)),
            b"ATI1" | b"BC4U" => Some(Picture::Blocks(Blocks::Bc4)),
            b"ATI2" | b"BC5U" => Some(Picture::Blocks(Blocks::Bc5)),
            // Signed channels: same blocks as BC4/BC5, decoded as signed data rather than as
            // levels (`Blocks::Bc4Snorm`/`Bc5Snorm`, `src/readers/bcn/block_formats.rs`).
            b"BC4S" => Some(Picture::Blocks(Blocks::Bc4Snorm)),
            b"BC5S" => Some(Picture::Blocks(Blocks::Bc5Snorm)),
            // The fourCC field also carries unnamed `D3DFMT` numbers in the same 4 bytes; anything
            // no name matched is looked up as a number.
            _ => numeric_picture(u32::from_le_bytes(*fourcc)),
        };
    }

    // Uncompressed: flags pick the mask interpretation (writers disagree on extra flags), masks
    // locate the channels; each kind requires its own masks non-zero.
    let kind = if flags & DDPF_LUMINANCE != 0 {
        MaskedKind::Luminance
    } else if flags & DDPF_RGB != 0 {
        MaskedKind::Colour
    } else if flags & DDPF_ALPHA != 0 {
        MaskedKind::Alpha
    } else {
        return None;
    };

    let described = match kind {
        MaskedKind::Colour => masks[0] != 0 && masks[1] != 0 && masks[2] != 0,
        MaskedKind::Luminance => masks[0] != 0,
        MaskedKind::Alpha => masks[3] != 0,
    };

    if !described {
        return None;
    }

    Some(Picture::Samples(Samples::Masked { bits, masks, kind }))
}

/// Maps a `D3DFMT_*` number stored in a legacy fourCC field to the `Picture` of the equivalent
/// DXGI format (`dx10_picture`).
///
/// WHY: Direct3D 9 had no fourCC names for wide and float layouts, so tools wrote the numeric
/// `D3DFMT` value in the fourCC field; each arm below is `D3DFMT -> DXGI_FORMAT`.
fn numeric_picture(value: u32) -> Option<Picture> {
    dx10_picture(match value {
        36 => 11,  // D3DFMT_A16B16G16R16 -> DXGI_FORMAT_R16G16B16A16_UNORM
        110 => 13, // D3DFMT_Q16W16V16U16 -> DXGI_FORMAT_R16G16B16A16_SNORM
        111 => 54, // D3DFMT_R16F -> DXGI_FORMAT_R16_FLOAT
        112 => 34, // D3DFMT_G16R16F -> DXGI_FORMAT_R16G16_FLOAT
        113 => 10, // D3DFMT_A16B16G16R16F -> DXGI_FORMAT_R16G16B16A16_FLOAT
        114 => 41, // D3DFMT_R32F -> DXGI_FORMAT_R32_FLOAT
        115 => 16, // D3DFMT_G32R32F -> DXGI_FORMAT_R32G32_FLOAT
        116 => 2,  // D3DFMT_A32B32G32R32F -> DXGI_FORMAT_R32G32B32A32_FLOAT
        _ => return None,
    })
}

/// Maps a `DX10` header's DXGI format number to a `Picture`; `None` for any number not listed.
///
/// Ranges cover typeless/UNORM/sRGB (or UNORM/SNORM) variants of one block format because they
/// store identical blocks. GOTCHA: sRGB variants (`72`, `75`, `78`, `99`, `29`, `91`) are decoded
/// as UNORM — no sRGB gamma conversion is applied here.
fn dx10_picture(format: u32) -> Option<Picture> {
    match format {
        70..=72 => Some(Picture::Blocks(Blocks::Bc1)),
        73..=75 => Some(Picture::Blocks(Blocks::Bc2)),
        76..=78 => Some(Picture::Blocks(Blocks::Bc3)),
        // BC4: 79 TYPELESS / 80 UNORM decode unsigned, 81 SNORM decodes signed; BC5 likewise
        // (82 TYPELESS / 83 UNORM / 84 SNORM).
        79..=81 => Some(Picture::Blocks(match format {
            81 => Blocks::Bc4Snorm,
            _ => Blocks::Bc4,
        })),
        82..=84 => Some(Picture::Blocks(match format {
            84 => Blocks::Bc5Snorm,
            _ => Blocks::Bc5,
        })),
        // BC6H: 95 UF16 (unsigned light), 96 SF16 (signed light); both return `Texels::Light` and
        // are tone-mapped (`src/readers/tone_map.rs`), values below zero landing on black.
        95 => Some(Picture::Blocks(Blocks::Bc6h)),
        96 => Some(Picture::Blocks(Blocks::Bc6hSf16)),
        97..=99 => Some(Picture::Blocks(Blocks::Bc7)),

        2 => Some(Picture::Samples(Samples::Colour(Order::Rgba, Sample::F32))),
        10 => Some(Picture::Samples(Samples::Colour(Order::Rgba, Sample::F16))),
        11 => Some(Picture::Samples(Samples::Colour(Order::Rgba, Sample::U16))),
        13 => Some(Picture::Samples(Samples::Colour(
            Order::Rgba,
            Sample::Snorm16,
        ))),
        16 => Some(Picture::Samples(Samples::RedGreen(Sample::F32))),
        24 => Some(Picture::Samples(Samples::Rgb10a2)),
        26 => Some(Picture::Samples(Samples::Rgb11_11_10)),
        28 | 29 => Some(Picture::Samples(Samples::Colour(Order::Rgba, Sample::U8))),
        31 => Some(Picture::Samples(Samples::Colour(
            Order::Rgba,
            Sample::Snorm8,
        ))),
        34 => Some(Picture::Samples(Samples::RedGreen(Sample::F16))),
        35 => Some(Picture::Samples(Samples::RedGreen(Sample::U16))),
        37 => Some(Picture::Samples(Samples::RedGreen(Sample::Snorm16))),
        // Depth formats are drawn as one-channel grey rather than refused: 40 D32_FLOAT and 41
        // R32_FLOAT -> Red(F32) (tone-mapped as light); 45 D24_UNORM_S8_UINT and 46
        // R24_UNORM_X8_TYPELESS -> low 24 bits luminance (stencil ignored); 55 D16_UNORM and 56
        // R16_UNORM -> Red(U16) (level). Stencil-only views (47, 22) are unmapped -> None. Depth
        // numbers are interleaved among colour siblings, so they are annotated in place here.
        40 => Some(Picture::Samples(Samples::Red(Sample::F32))),
        41 => Some(Picture::Samples(Samples::Red(Sample::F32))),
        45 | 46 => Some(Picture::Samples(Samples::Masked {
            bits: 32,
            masks: [0x00FF_FFFF, 0, 0, 0],
            kind: MaskedKind::Luminance,
        })),
        // Colour siblings: 49 R8G8_UNORM, 51 R8G8_SNORM, 54 R16_FLOAT, 56 R16_UNORM, 58
        // R16_SNORM, 61 R8_UNORM, 63 R8_SNORM.
        49 => Some(Picture::Samples(Samples::RedGreen(Sample::U8))),
        51 => Some(Picture::Samples(Samples::RedGreen(Sample::Snorm8))),
        54 => Some(Picture::Samples(Samples::Red(Sample::F16))),
        55 => Some(Picture::Samples(Samples::Red(Sample::U16))),
        56 => Some(Picture::Samples(Samples::Red(Sample::U16))),
        58 => Some(Picture::Samples(Samples::Red(Sample::Snorm16))),
        61 => Some(Picture::Samples(Samples::Red(Sample::U8))),
        63 => Some(Picture::Samples(Samples::Red(Sample::Snorm8))),
        // 67 R9G9B9E5_SHAREDEXP; 85 B5G6R5_UNORM, 86 B5G5R5A1_UNORM; 87 B8G8R8A8_UNORM and 91
        // B8G8R8A8_UNORM_SRGB (Bgra), 88 B8G8R8X8_UNORM (Bgrx).
        67 => Some(Picture::Samples(Samples::Rgb9e5)),
        85 => Some(Picture::Samples(Samples::Rgb565 { alpha: false })),
        86 => Some(Picture::Samples(Samples::Rgb565 { alpha: true })),
        87 | 91 => Some(Picture::Samples(Samples::Colour(Order::Bgra, Sample::U8))),
        88 => Some(Picture::Samples(Samples::Colour(Order::Bgrx, Sample::U8))),

        _ => None,
    }
}

/// Reads only the mip level at `(offset, bytes)` of the first face; `seek` skips earlier levels.
///
/// ORDER: reject if `offset + bytes > decode_budget_bytes()` (GOTCHA: the budget is checked
/// against the level's end offset, header + preceding levels + level, not `bytes` alone) ->
/// reject if file metadata length `< offset + bytes` (before allocating) -> seek -> `read_exact`
/// into a `bytes`-sized buffer. `None` on any failure.
fn read_level(path: &Path, offset: usize, bytes: usize) -> Option<Vec<u8>> {
    if offset as u64 + bytes as u64 > decode_budget_bytes() {
        return None;
    }

    let mut file = File::open(path).ok()?;

    if file.metadata().ok()?.len() < offset as u64 + bytes as u64 {
        return None;
    }

    file.seek(SeekFrom::Start(offset as u64)).ok()?;

    let mut level = vec![0u8; bytes];
    file.read_exact(&mut level).ok()?;

    Some(level)
}

/// Decodes a block-compressed level (`width` x `height` texels) into level-sized RGBA pixels
/// (4 bytes per texel; `decode` resizes and swaps to BGRA).
///
/// Every `Blocks` variant except BC6H (`Bc6h`, `Bc6hSf16`) returns `Texels::Levels`; BC6H returns
/// `Texels::Light` (linear RGB f32), passed through `ToneMap::encode` per channel here with alpha
/// 255, so signed values below zero land on black (`src/readers/tone_map.rs`).
/// Blocks are row-major, `ceil(width/4)` x `ceil(height/4)` of `block_bytes` each; texels past
/// `width`/`height` are clipped. `None` if `level` is shorter than the block grid.
fn decode_blocks(
    blocks: Blocks,
    level: &[u8],
    width: u32,
    height: u32,
    tone: ToneMap,
) -> Option<Vec<u8>> {
    let block_bytes = blocks.block_bytes();
    let wide = width.div_ceil(4) as usize;
    let high = height.div_ceil(4) as usize;

    if level.len() < wide.checked_mul(high)?.checked_mul(block_bytes)? {
        return None;
    }

    let mut pixels = vec![0u8; width as usize * height as usize * 4];
    let stride = width as usize * 4;

    for block_y in 0..high {
        for block_x in 0..wide {
            let start = (block_y * wide + block_x) * block_bytes;
            let texels = match blocks.decode(&level[start..start + block_bytes]) {
                Texels::Levels(levels) => levels,
                Texels::Light(light) => light.map(|texel| {
                    [
                        tone.encode(texel[0]),
                        tone.encode(texel[1]),
                        tone.encode(texel[2]),
                        255,
                    ]
                }),
            };

            for y in 0..4 {
                let row = block_y * 4 + y;
                if row >= height as usize {
                    break;
                }

                for x in 0..4 {
                    let column = block_x * 4 + x;
                    if column >= width as usize {
                        break;
                    }

                    let at = row * stride + column * 4;
                    pixels[at..at + 4].copy_from_slice(&texels[y * 4 + x]);
                }
            }
        }
    }

    Some(pixels)
}

/// Decodes an uncompressed level (`width` x `height` texels) into level-sized RGBA pixels
/// (4 bytes per texel; `decode` resizes and swaps to BGRA).
///
/// `stride = samples.bytes_per_pixel()`; `None` if `level` is shorter than `width * height *
/// stride` or a sample cannot be read. `ToneMap` is applied only by float samples (`F16`, `F32`)
/// and the packed HDR arms (`Rgb11_11_10`, `Rgb9e5`); integer/SNORM levels and alpha are not
/// tone-mapped. Per-format layout: `Samples` variant docs.
fn decode_samples(
    samples: Samples,
    level: &[u8],
    width: u32,
    height: u32,
    tone: ToneMap,
) -> Option<Vec<u8>> {
    let count = width as usize * height as usize;
    let stride = samples.bytes_per_pixel()?;

    if level.len() < count.checked_mul(stride)? {
        return None;
    }

    let mut pixels = vec![0u8; count * 4];

    for index in 0..count {
        let pixel = &level[index * stride..][..stride];

        let texel = match samples {
            Samples::Masked { masks, kind, .. } => masked_texel(pixel, masks, kind)?,
            Samples::Red(sample) => {
                let value = sample_level(sample, pixel, tone);
                [value, value, value, 255]
            }
            Samples::RedGreen(sample) => {
                let sample_bytes = sample.bytes();
                [
                    sample_level(sample, &pixel[..sample_bytes], tone),
                    sample_level(sample, &pixel[sample_bytes..], tone),
                    sample.zero_level(),
                    255,
                ]
            }
            Samples::Colour(order, sample) => colour_texel(order, sample, pixel, tone),
            Samples::Rgb10a2 => {
                let packed = u32::from_le_bytes(pixel.try_into().ok()?);

                [
                    narrow_ten(packed & 0x3FF),
                    narrow_ten((packed >> 10) & 0x3FF),
                    narrow_ten((packed >> 20) & 0x3FF),
                    (((packed >> 30) & 0x3) * 85) as u8,
                ]
            }
            Samples::Rgb11_11_10 => {
                let packed = u32::from_le_bytes(pixel.try_into().ok()?);

                // R bits 0..11, G 11..22 (5-bit exp + 6-bit mantissa each), B 22..32 (5-bit exp +
                // 5-bit mantissa); all tone-mapped, alpha 255.
                [
                    tone.encode(partial_float(packed & 0x7FF, 6)),
                    tone.encode(partial_float((packed >> 11) & 0x7FF, 6)),
                    tone.encode(partial_float((packed >> 22) & 0x3FF, 5)),
                    255,
                ]
            }
            Samples::Rgb9e5 => {
                let packed = u32::from_le_bytes(pixel.try_into().ok()?);
                // One shared exponent (bits 27..32, bias 15) scales three 9-bit mantissas with no
                // implied leading one: channel = mantissa * 2^(exp - 15 - 9) = mantissa * shared;
                // the all-zero word is zero. Tone-mapped (`tone.encode`).
                let shared = 2f32.powi((packed >> 27) as i32 - 24);

                [
                    tone.encode((packed & 0x1FF) as f32 * shared),
                    tone.encode(((packed >> 9) & 0x1FF) as f32 * shared),
                    tone.encode(((packed >> 18) & 0x1FF) as f32 * shared),
                    255,
                ]
            }
            Samples::Rgb565 { alpha } => {
                let packed = u16::from_le_bytes(pixel.try_into().ok()?);

                if alpha {
                    [
                        bcn::widen_5(((packed >> 10) & 0x1F) as u8),
                        bcn::widen_5(((packed >> 5) & 0x1F) as u8),
                        bcn::widen_5((packed & 0x1F) as u8),
                        if packed & 0x8000 != 0 { 255 } else { 0 },
                    ]
                } else {
                    bcn::wide_colour(packed)
                }
            }
        };

        pixels[index * 4..index * 4 + 4].copy_from_slice(&texel);
    }

    Some(pixels)
}

/// Converts one masked pixel (little-endian word from `pixel`'s bytes) to RGBA.
///
/// `Colour` reads R/G/B from `masks[0..3]`, `Luminance` replicates `masks[0]` into R/G/B,
/// `Alpha` writes `masks[3]` into alpha over black; for `Colour`/`Luminance` a non-zero `masks[3]`
/// overrides alpha (else 255). `None` when a required mask is zero (`masked_channel`).
fn masked_texel(pixel: &[u8], masks: [u32; 4], kind: MaskedKind) -> Option<[u8; 4]> {
    let mut word = 0u32;
    for (index, byte) in pixel.iter().enumerate() {
        word |= (*byte as u32) << (8 * index);
    }

    let mut texel = [0u8, 0, 0, 255];

    match kind {
        MaskedKind::Colour => {
            texel[0] = masked_channel(word, masks[0])?;
            texel[1] = masked_channel(word, masks[1])?;
            texel[2] = masked_channel(word, masks[2])?;
        }
        MaskedKind::Luminance => {
            let value = masked_channel(word, masks[0])?;
            texel[0] = value;
            texel[1] = value;
            texel[2] = value;
        }
        MaskedKind::Alpha => {
            texel = [0, 0, 0, masked_channel(word, masks[3])?];
        }
    }

    // Optional alpha mask for Colour/Luminance: non-zero `masks[3]` overrides the default 255,
    // zero leaves opaque. `Alpha` kind already wrote `masks[3]` and is skipped here.
    if !matches!(kind, MaskedKind::Alpha) && masks[3] != 0 {
        texel[3] = masked_channel(word, masks[3])?;
    }

    Some(texel)
}

/// Extracts the channel named by `mask` from little-endian `word` and scales it to 0..=255 by
/// the mask's own bit width: `(value * 255 + full/2) / full` with `full = (1 << width) - 1`.
///
/// `None` if `mask == 0`. Scaling by the mask width is what lets 5/6-bit masks in a 16-bit 565
/// texture and a 32-bit layout share this one reader.
fn masked_channel(word: u32, mask: u32) -> Option<u8> {
    if mask == 0 {
        return None;
    }

    let shift = mask.trailing_zeros();
    let width = (mask >> shift).count_ones();
    let value = ((word & mask) >> shift) as u64;
    let full = (1u64 << width) - 1;

    Some((((value * 255) + full / 2) / full) as u8)
}

/// Reorders one packed colour pixel (`Order`) to RGBA: colour samples via `sample_level` (tone
/// map for floats), fourth sample via `sample_alpha`; `Order::Bgrx` forces alpha 255.
fn colour_texel(
    order: Order,
    sample: Sample,
    pixel: &[u8],
    tone: crate::readers::tone_map::ToneMap,
) -> [u8; 4] {
    let width = sample.bytes();

    let texel = |index: usize| &pixel[index * width..][..width];

    match order {
        Order::Rgba => [
            sample_level(sample, texel(0), tone),
            sample_level(sample, texel(1), tone),
            sample_level(sample, texel(2), tone),
            sample_alpha(sample, texel(3)),
        ],
        Order::Bgra => [
            sample_level(sample, texel(2), tone),
            sample_level(sample, texel(1), tone),
            sample_level(sample, texel(0), tone),
            sample_alpha(sample, texel(3)),
        ],
        Order::Bgrx => [
            sample_level(sample, texel(2), tone),
            sample_level(sample, texel(1), tone),
            sample_level(sample, texel(0), tone),
            255,
        ],
    }
}

/// Maps one non-alpha colour sample to an 8-bit level.
///
/// `U8`/`U16` UNORM widen; `F16`/`F32` hold light and go through `tone.encode` (same path as
/// `.exr`/Radiance `.hdr` in `src/ui/preview_window/pixels.rs::tone_mapped_image`); `Snorm8`/
/// `Snorm16` are data remapped by `bcn::snorm8_to_level`/`snorm16_to_level` with no curve.
fn sample_level(sample: Sample, bytes: &[u8], tone: crate::readers::tone_map::ToneMap) -> u8 {
    match sample {
        Sample::U8 => bytes[0],
        Sample::U16 => narrow_sixteen(u16::from_le_bytes([bytes[0], bytes[1]])),
        Sample::F16 => tone.encode(bcn::half_to_float(u16::from_le_bytes([bytes[0], bytes[1]]))),
        Sample::F32 => tone.encode(f32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])),
        // Signed data is not light, so no curve is applied to it: it is drawn at the level
        // its own range puts it at, which is what a tool that opens such a file shows.
        Sample::Snorm8 => bcn::snorm8_to_level(bytes[0]),
        Sample::Snorm16 => bcn::snorm16_to_level(u16::from_le_bytes([bytes[0], bytes[1]])),
    }
}

/// Maps one alpha sample to 8-bit coverage: `U8`/`U16` widen, `F16`/`F32` clamp via
/// `narrow_float` (non-finite -> 0, no tone curve); `Snorm8`/`Snorm16` have no alpha channel
/// (the fourth signed sample is data) -> 255 opaque.
fn sample_alpha(sample: Sample, bytes: &[u8]) -> u8 {
    match sample {
        Sample::U8 => bytes[0],
        Sample::U16 => narrow_sixteen(u16::from_le_bytes([bytes[0], bytes[1]])),
        Sample::F16 => narrow_float(bcn::half_to_float(u16::from_le_bytes([bytes[0], bytes[1]]))),
        Sample::F32 => narrow_float(f32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])),
        // Signed channels are data around zero, not coverage; formats with a fourth SNORM
        // sample (`R8G8B8A8_SNORM`, `R16G16B16A16_SNORM`) store another signed number there, so
        // the texel is drawn opaque (255).
        Sample::Snorm8 | Sample::Snorm16 => 255,
    }
}

/// UNORM 16-bit -> 8-bit level, rounded: `(value * 255 + 32767) / 65535`.
fn narrow_sixteen(value: u16) -> u8 {
    ((value as u32 * 255 + 32_767) / 65_535) as u8
}

/// UNORM 10-bit -> 8-bit level, rounded: `(value * 255 + 511) / 1023`.
fn narrow_ten(value: u32) -> u8 {
    ((value * 255 + 511) / 1023) as u8
}

/// Clamps a float to 0..=1 (non-finite -> 0), rounds to 8-bit; no tone curve.
fn narrow_float(value: f32) -> u8 {
    let clamped = if value.is_finite() {
        value.clamp(0.0, 1.0)
    } else {
        0.0
    };

    (clamped * 255.0 + 0.5) as u8
}

/// Decodes one unsigned packed-float channel (`R11G11B10_FLOAT`) from `bits`: the low
/// `mantissa_bits` are the mantissa, the bits above are a 5-bit exponent biased by 15.
///
/// CONTRACT: no sign bit (always non-negative); exponent 0 = subnormal
/// `mantissa * 2^(-14 - mantissa_bits)` (not flushed to zero); exponent 31 = `+inf` (mantissa 0)
/// or `NaN`; otherwise `(1 + mantissa / 2^mantissa_bits) * 2^(exp - 15)`.
fn partial_float(bits: u32, mantissa_bits: u32) -> f32 {
    let exponent = bits >> mantissa_bits;
    let mantissa = bits & ((1 << mantissa_bits) - 1);

    if exponent == 0 {
        mantissa as f32 * 2f32.powi(-14 - mantissa_bits as i32)
    } else if exponent == 0x1F {
        if mantissa == 0 {
            f32::INFINITY
        } else {
            f32::NAN
        }
    } else {
        (1.0 + mantissa as f32 / (1 << mantissa_bits) as f32) * 2f32.powi(exponent as i32 - 15)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    fn temp_dds(name: &str, bytes: &[u8]) -> std::path::PathBuf {
        let dir = std::env::temp_dir().join("rhp-dds-tests");
        let _ = std::fs::create_dir_all(&dir);
        let path = dir.join(name);
        let mut f = File::create(&path).expect("create temp dds");
        f.write_all(bytes).expect("write temp dds");
        path
    }

    fn rgba_dds(width: u32, height: u32, pixels: &[u8]) -> Vec<u8> {
        let mut bytes = vec![0u8; HEADER_BYTES];
        bytes[0..4].copy_from_slice(&MAGIC.to_le_bytes());
        bytes[4..8].copy_from_slice(&124u32.to_le_bytes()); // dwSize
        bytes[12..16].copy_from_slice(&height.to_le_bytes());
        bytes[16..20].copy_from_slice(&width.to_le_bytes());
        bytes[76..80].copy_from_slice(&32u32.to_le_bytes()); // ddspf.dwSize
        bytes[80..84].copy_from_slice(&(DDPF_RGB | 0x1).to_le_bytes()); // RGB + ALPHAPIXELS
        bytes[88..92].copy_from_slice(&32u32.to_le_bytes()); // dwRGBBitCount
        bytes[92..96].copy_from_slice(&0x0000_00ffu32.to_le_bytes()); // R
        bytes[96..100].copy_from_slice(&0x0000_ff00u32.to_le_bytes()); // G
        bytes[100..104].copy_from_slice(&0x00ff_0000u32.to_le_bytes()); // B
        bytes[104..108].copy_from_slice(&0xff00_0000u32.to_le_bytes()); // A
        bytes.extend_from_slice(pixels);
        bytes
    }

    #[test]
    fn rejects_malformed_truncated_and_oversized_headers() {
        assert!(is_dds_file(Path::new("tex.DDS")));
        assert!(!is_dds_file(Path::new("tex.png")));

        let short = temp_dds("short.dds", b"DDS ");
        assert_eq!(dimensions(&short), None);
        assert_eq!(decode(&short, 4, 4), None);

        let mut bad_magic = vec![0u8; HEADER_BYTES];
        bad_magic[0..4].copy_from_slice(b"NOPE");
        let bad_magic_path = temp_dds("bad-magic.dds", &bad_magic);
        assert_eq!(dimensions(&bad_magic_path), None);

        // Oversized header: `decode` rejects on `frame_bytes_within_budget` before allocating.
        let huge = rgba_dds(100_000, 100_000, &[]);
        let huge_path = temp_dds("huge.dds", &huge);
        assert_eq!(decode(&huge_path, 64, 64), None);

        // 2x2 RGBA header with 4 payload bytes: `dimensions` still reads, `decode` -> None.
        let truncated = rgba_dds(2, 2, &[0u8; 4]);
        let trunc_path = temp_dds("trunc.dds", &truncated);
        assert_eq!(dimensions(&trunc_path), Some((2, 2)));
        assert_eq!(decode(&trunc_path, 2, 2), None);
        assert_eq!(decode(&trunc_path, 0, 2), None);

        for p in [short, bad_magic_path, huge_path, trunc_path] {
            let _ = std::fs::remove_file(p);
        }
    }

    #[test]
    fn decodes_uncompressed_rgba_dds_and_partial_float() {
        // 1x1 RGBA pixel (R=0x10, G=0x20, B=0x30, A=0xff) -> BGRA [0x30, 0x20, 0x10, 0xff]
        let dds = rgba_dds(1, 1, &[0x10, 0x20, 0x30, 0xff]);
        let path = temp_dds("valid-1x1.dds", &dds);
        assert_eq!(dimensions(&path), Some((1, 1)));
        let bgra = decode(&path, 1, 1).expect("decode 1x1 rgba dds");
        assert_eq!(bgra, vec![0x30, 0x20, 0x10, 0xff]);
        let _ = std::fs::remove_file(path);

        assert_eq!(partial_float(0, 6), 0.0);
        assert_eq!(partial_float(15 << 6, 6), 1.0);
        assert!(partial_float(0x1f << 6, 6).is_infinite());
        assert!(partial_float((0x1f << 6) | 1, 6).is_nan());
    }
}
