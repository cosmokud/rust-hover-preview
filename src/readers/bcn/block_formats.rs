//! BC1–BC5 level block decoders, plus the shared plumbing every BCN format is read through: the
//! bit stream (`Bits`), the decoded output shape (`Texels`), the format/size dispatch (`Blocks`),
//! and the sample conversions (`half_to_float`, `snorm8_to_level`, `snorm16_to_level`).
//!
//! BC6H (`src/readers/bcn/bc6h.rs`) and BC7 (`src/readers/bcn/bc7.rs`) are dispatched from
//! `Blocks::decode` here but decoded there.

use super::bc6h::bc6h;
use super::bc7::bc7;

/// A 16-byte block as a bit stream: 128 bits, least-significant bit of the first byte first
/// (`u128::from_le_bytes`).
///
/// UNIT: bit `position` of `value` is stream bit `position`; `position` only moves forward via
/// `read`. Fields are not byte-aligned and not struct-shaped — BC6H's are interleaved differently
/// in each of its fourteen modes — so reads are field-at-a-time `peek`/`read` on the whole block.
pub(super) struct Bits {
    value: u128,
    position: usize,
}

impl Bits {
    /// CONTRACT: `None` unless `block.len() == 16` (exact); BC6H and BC7 blocks are always 16 bytes
    /// (`Blocks::block_bytes`).
    pub(super) fn new(block: &[u8]) -> Option<Self> {
        let bytes: [u8; 16] = block.try_into().ok()?;

        Some(Self {
            value: u128::from_le_bytes(bytes),
            position: 0,
        })
    }

    /// The next `bits` bits, consumed. `bits <= 16` (the mask clamps to 16; no caller reads more).
    pub(super) fn read(&mut self, bits: usize) -> u16 {
        let value = self.peek(0, bits);
        self.position += bits;

        value
    }

    /// `bits` bits `offset` past the read cursor, not consumed.
    ///
    /// GOTCHA: reading past bit 128 returns zero instead of panicking — the last index of a block
    /// can ask for more bits than remain, and the formats treat that as a block with no texels.
    pub(super) fn peek(&self, offset: usize, bits: usize) -> u16 {
        if bits == 0 {
            return 0;
        }

        let shift = self.position + offset;
        if shift >= 128 {
            return 0;
        }

        (self.value >> shift) as u16 & ((1u32 << bits.min(16)) - 1) as u16
    }
}

/// The sixteen texels of one block, as the format holds them.
///
/// All level formats (BC1–BC5, BC4/BC5 SNORM, BC7) yield `Levels`; only BC6H (`Bc6h`,
/// `Bc6hSf16`) yields `Light`. The variant decides whether a tone map is applied
/// (`src/readers/dds_image.rs`), so the decoder — via `Blocks::decode` — reports it rather than
/// the caller guessing from the format.
pub enum Texels {
    /// RGBA8 levels, four bytes per texel in R, G, B, A order.
    Levels([[u8; 4]; 16]),
    /// Linear light: RGB floats decoded from half-float bits, not yet tone-mapped. Signed
    /// `Bc6hSf16` values can be negative.
    Light([[f32; 3]; 16]),
}

/// A block-compressed format; every block is a 4x4 texel square regardless of the file's shape.
#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Blocks {
    Bc1,
    Bc2,
    Bc3,
    Bc4,
    /// BC4 blocks whose endpoints are read as signed numbers and remapped to levels
    /// (`snorm8_to_level`); e.g. a height map or a difference between renders.
    Bc4Snorm,
    Bc5,
    /// BC5 blocks (normally a normal map's X/Y) whose endpoints are read as signed numbers and
    /// remapped to levels (`snorm8_to_level`); the missing Z channel is drawn mid-range (128).
    Bc5Snorm,
    Bc6h,
    /// Signed BC6H (`BC6H_SF16` vs unsigned `BC6H_UF16`): half-float endpoints spanning both signs,
    /// for negative radiance or signed displacement.
    Bc6hSf16,
    Bc7,
}

impl Blocks {
    /// Bytes per block: 8 for `Bc1`, `Bc4`, `Bc4Snorm`; 16 for the rest.
    pub fn block_bytes(self) -> usize {
        match self {
            // 8: BC1 (one colour block), BC4/BC4Snorm (one gradient block). 16: BC2/BC3 (alpha
            // block + colour block), BC5/BC5Snorm (two gradient blocks), BC6H, BC7.
            Blocks::Bc1 | Blocks::Bc4 | Blocks::Bc4Snorm => 8,
            Blocks::Bc2
            | Blocks::Bc3
            | Blocks::Bc5
            | Blocks::Bc5Snorm
            | Blocks::Bc6h
            | Blocks::Bc6hSf16
            | Blocks::Bc7 => 16,
        }
    }

    /// The sixteen texels of one block.
    ///
    /// CONTRACT: `block.len() == self.block_bytes()` (callers slice exactly that many, see
    /// `src/readers/dds_image.rs`); BC6H/BC7 require exactly 16 (`Bits::new`).
    pub fn decode(self, block: &[u8]) -> Texels {
        match self {
            Blocks::Bc1 | Blocks::Bc2 | Blocks::Bc3 => {
                // BC1's whole block is colour; BC2/BC3 are 8 bytes of alpha followed by the
                // colour block (`block[8..16]`).
                let colour = if self == Blocks::Bc1 {
                    &block[0..8]
                } else {
                    &block[8..16]
                };

                let mut texels = colour_texels(colour, self == Blocks::Bc1);

                match self {
                    Blocks::Bc1 => {}
                    Blocks::Bc2 => narrow_alpha(&mut texels, &block[0..8]),
                    _ => gradient_alpha(&mut texels, &block[0..8], AlphaChannel::Alpha),
                }

                Texels::Levels(texels)
            }
            Blocks::Bc4 | Blocks::Bc4Snorm => {
                let mut texels = [[0u8, 0, 0, 255]; 16];

                if self == Blocks::Bc4Snorm {
                    gradient_signed(&mut texels, block, AlphaChannel::Red);
                } else {
                    gradient_alpha(&mut texels, block, AlphaChannel::Red);
                }

                // One channel in the gradient block's format, drawn as grey: copy R into G and B
                // (alpha stays 255).
                for texel in &mut texels {
                    texel[1] = texel[0];
                    texel[2] = texel[0];
                }

                Texels::Levels(texels)
            }
            Blocks::Bc5 | Blocks::Bc5Snorm => {
                let signed = self == Blocks::Bc5Snorm;

                // Missing third channel: 0 (black) for unsigned BC5, 128 (mid-level = zero) for
                // BC5_SNORM, since the Z a normal map omits is a zero rather than an absence.
                let mut texels = [[0u8, 0, if signed { 128 } else { 0 }, 255]; 16];

                if signed {
                    gradient_signed(&mut texels, &block[0..8], AlphaChannel::Red);
                    gradient_signed(&mut texels, &block[8..16], AlphaChannel::Green);
                } else {
                    gradient_alpha(&mut texels, &block[0..8], AlphaChannel::Red);
                    gradient_alpha(&mut texels, &block[8..16], AlphaChannel::Green);
                }

                Texels::Levels(texels)
            }
            Blocks::Bc6h => Texels::Light(bc6h(block, false)),
            Blocks::Bc6hSf16 => Texels::Light(bc6h(block, true)),
            Blocks::Bc7 => Texels::Levels(bc7(block)),
        }
    }
}

/// Which texel channel a gradient block's decoded values are written into.
#[derive(Clone, Copy)]
enum AlphaChannel {
    Alpha,
    Red,
    Green,
}

/// IEEE 754 binary16 bit pattern -> `f32`; handles subnormals, signed zero, ±Inf and NaN.
pub fn half_to_float(bits: u16) -> f32 {
    let sign = (bits >> 15) as u32;
    let exponent = ((bits >> 10) & 0x1F) as u32;
    let mantissa = (bits & 0x3FF) as u32;

    let value = match exponent {
        // Subnormal: mantissa * 2^-24 (half's smallest exponent 2^-14 times its 2^-10 fraction).
        0 => mantissa as f32 * 2.0f32.powi(-24),
        0x1F => {
            if mantissa == 0 {
                f32::INFINITY
            } else {
                f32::NAN
            }
        }
        _ => (1.0 + mantissa as f32 / 1024.0) * 2.0f32.powi(exponent as i32 - 15),
    };

    if sign == 0 {
        value
    } else {
        -value
    }
}

// ---- signed samples: the SNORM side of the same formats ------------------------------
//
// SNORM holds signed numbers (-1..1): normal map X/Y, height below a plane, render deltas. A
// preview remaps them over the display range so negative is dark, zero is mid-level (128), and
// positive is light — drawn as a picture of the data, like a BC4 mask drawn as grey.

/// Signed i8 sample (as raw two's-complement `u8`) -> display level `0..=255`.
///
/// GOTCHA: matches the DirectXTex/GPU conversion rather than a symmetric remap: both `-128` and
/// `-127` (raw 128, 129) map to 0, i8 0 maps to 128, and the negative half is 0..=126 rather than
/// 0..=127. Extremes are pinned by tests in `src/readers/bcn.rs`.
pub fn snorm8_to_level(value: u8) -> u8 {
    match value.cmp(&128) {
        std::cmp::Ordering::Less => value + 128,
        std::cmp::Ordering::Equal => 0,
        std::cmp::Ordering::Greater => value - 129,
    }
}

/// Signed i16 sample (as raw `u16`) -> display level `0..=255`: `i16 / 32767`, clamped to
/// `-1.0`, remapped to `0..=1` and rounded.
pub fn snorm16_to_level(value: u16) -> u8 {
    let signed = ((value as i16) as f32 / 32767.0).max(-1.0);

    ((signed * 0.5 + 0.5) * 255.0).round() as u8
}

// ---- BC1, BC2 and BC3: two 565 colours and two bits a texel -------------------------

/// The four colours a BC1, BC2 or BC3 block offers and the 2-bit-per-texel selectors that choose
/// between them.
fn colour_texels(block: &[u8], bc1: bool) -> [[u8; 4]; 16] {
    let first = u16::from_le_bytes([block[0], block[1]]);
    let second = u16::from_le_bytes([block[2], block[3]]);

    let start = wide_colour(first);
    let end = wide_colour(second);

    // Two colours are the block's endpoints, two are interpolated. BC1 with `first <= second` is
    // the 3-colour form: colour 2 is the 1:1 midpoint, colour 3 is transparent black (its
    // punch-through alpha) — read the order, do not correct it. BC1 with `first > second` (and
    // always BC2/BC3) is the 4-colour form: colour 2 = (2*first + second)/3, colour 3 =
    // (first + 2*second)/3.
    let colours: [[u8; 4]; 4] = if bc1 && first <= second {
        [start, end, between(start, end, 1, 1), [0, 0, 0, 0]]
    } else {
        [
            start,
            end,
            between(start, end, 2, 1),
            between(start, end, 1, 2),
        ]
    };

    let mut texels = [[0u8; 4]; 16];
    for row in 0..4 {
        let packed = block[4 + row];

        for column in 0..4 {
            let index = ((packed >> (2 * column)) & 0x3) as usize;
            texels[row * 4 + column] = colours[index];
        }
    }

    texels
}

/// BC2 alpha: eight bytes of 4-bit alpha nibbles (low nibble first), each replicated to 8 bits
/// (`(n << 4) | n`).
fn narrow_alpha(texels: &mut [[u8; 4]; 16], block: &[u8]) {
    for (index, byte) in block.iter().enumerate() {
        let low = byte & 0x0F;
        let high = byte >> 4;

        texels[index * 2][3] = (low << 4) | low;
        texels[index * 2 + 1][3] = (high << 4) | high;
    }
}

/// BC3/BC4/BC5 unsigned gradient block: two endpoint bytes and 16 3-bit selector codes (48 bits,
/// little-endian from `block[2..8]`), written into `channel`.
///
/// Two codebooks, selected by endpoint order:
///
/// - `first <= second`: 4 interpolated values (`((5-step)*first + step*second)/5`, truncated) at
///   codes 2..=5, then hard 0 (code 6) and hard 255 (code 7).
/// - `first > second`: 6 interpolated values (`((7-step)*first + step*second)/7`, truncated) at
///   codes 2..=7.
///
/// So the `first <= second` codebook — not the larger-first one — is the one that can state 0 and
/// 255 exactly.
fn gradient_alpha(texels: &mut [[u8; 4]; 16], block: &[u8], channel: AlphaChannel) {
    let first = block[0];
    let second = block[1];

    let mut codes = [0u8; 8];
    codes[0] = first;
    codes[1] = second;

    if first <= second {
        for step in 1..5u32 {
            codes[1 + step as usize] =
                (((5 - step) * first as u32 + step * second as u32) / 5) as u8;
        }
        codes[6] = 0;
        codes[7] = 255;
    } else {
        for step in 1..7u32 {
            codes[1 + step as usize] =
                (((7 - step) * first as u32 + step * second as u32) / 7) as u8;
        }
    }

    let mut packed = 0u64;
    for (index, byte) in block[2..8].iter().enumerate() {
        packed |= (*byte as u64) << (8 * index);
    }

    for texel in 0..16 {
        let value = codes[((packed >> (3 * texel)) & 0x7) as usize];

        match channel {
            AlphaChannel::Alpha => texels[texel][3] = value,
            AlphaChannel::Red => texels[texel][0] = value,
            AlphaChannel::Green => texels[texel][1] = value,
        }
    }
}

/// BC4_SNORM / BC5_SNORM signed gradient block, decoded to display levels via `snorm8_to_level`.
///
/// Same codebook shape as `gradient_alpha`, over signed endpoint bytes (`i8`):
///
/// - `first > second` (signed compare): 6 interpolated values at codes 2..=7.
/// - `first <= second`: 4 interpolated values at codes 2..=5, then hard `-127` (code 6) and hard
///   `127` (code 7) — the ends of the signed range.
///
/// Differences from `gradient_alpha`: the comparison is signed (bytes >= 0x80 sort below zero),
/// and the fractions are rounded (`+ 32768 >> 16`) rather than truncated, matching the reference
/// this path was checked against; unsigned truncates and differs by at most one level.
fn gradient_signed(texels: &mut [[u8; 4]; 16], block: &[u8], channel: AlphaChannel) {
    // UNIT: Q16 fixed point of 1/7..6/7 and 1/5..4/5 (`round(65536 * k/7)` etc.).
    const SEVENTHS: [i32; 6] = [9363, 18724, 28086, 37450, 46812, 56173];
    const FIFTHS: [i32; 4] = [13107, 26215, 39321, 52429];

    // Clamp the out-of-range encoding `i8::MIN` (-128, one step past -1.0 at /127 scale) to -127.
    let mut codes = [0i32; 8];
    codes[0] = (block[0] as i8).max(-127) as i32;
    codes[1] = (block[1] as i8).max(-127) as i32;

    if codes[0] > codes[1] {
        for step in 0..6usize {
            codes[2 + step] =
                (SEVENTHS[5 - step] * codes[0] + SEVENTHS[step] * codes[1] + 32768) >> 16;
        }
    } else {
        for step in 0..4usize {
            codes[2 + step] = (FIFTHS[3 - step] * codes[0] + FIFTHS[step] * codes[1] + 32768) >> 16;
        }
        codes[6] = -127;
        codes[7] = 127;
    }

    let mut packed = 0u64;
    for (index, byte) in block[2..8].iter().enumerate() {
        packed |= (*byte as u64) << (8 * index);
    }

    for texel in 0..16 {
        let value = snorm8_to_level(codes[((packed >> (3 * texel)) & 0x7) as usize] as u8);

        match channel {
            AlphaChannel::Alpha => texels[texel][3] = value,
            AlphaChannel::Red => texels[texel][0] = value,
            AlphaChannel::Green => texels[texel][1] = value,
        }
    }
}

/// 5-bit channel widened to 8 by repeating its top bits (`(v << 3) | (v >> 2)`).
pub fn widen_5(value: u8) -> u8 {
    (value << 3) | (value >> 2)
}

/// 6-bit channel widened to 8 (`(v << 2) | (v >> 4)`).
fn widen_6(value: u8) -> u8 {
    (value << 2) | (value >> 4)
}

/// RGB565 `u16` (R bits 15..11, G 10..5, B 4..0) widened to `[r, g, b, 255]`.
pub fn wide_colour(packed: u16) -> [u8; 4] {
    [
        widen_5(((packed >> 11) & 0x1F) as u8),
        widen_6(((packed >> 5) & 0x3F) as u8),
        widen_5((packed & 0x1F) as u8),
        255,
    ]
}

/// Weighted linear mix of two colours: `(start_weight * start + end_weight * end) / total`,
/// truncated per channel (used for the interpolated BC1 colours).
fn between(start: [u8; 4], end: [u8; 4], start_weight: u32, end_weight: u32) -> [u8; 4] {
    let total = start_weight + end_weight;
    let mut mixed = [0u8; 4];

    for channel in 0..4 {
        mixed[channel] = ((start_weight * start[channel] as u32 + end_weight * end[channel] as u32)
            / total) as u8;
    }

    mixed
}
