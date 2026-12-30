//! BC6H: HDR light in half-float endpoints; one block decodes to sixteen linear RGB numbers a
//! preview tone maps on the way to a frame (`src/readers/tone_map.rs`).
//!
//! Both file variants — unsigned `BC6H_UF16` (`signed = false`) and signed `BC6H_SF16`
//! (`signed = true`) — share the block layout and tables. The three steps that differ are branches
//! inside `bc6h`: endpoint sign-extension after delta add, `unquantize_signed` vs `unquantize`,
//! and the sign bit in `finish_unquantize`.

use super::bc7::{subset_of, FACTORS};
use super::block_formats::{half_to_float, Bits};

/// One of BC6H's fourteen modes (a row of the 5-bit mode table).
struct Bc6hMode {
    /// Endpoints after `[0]` are signed deltas from endpoint `[0]` (masked to `endpoint_bits`),
    /// which lets a mode spend fewer bits on them; false = all endpoints stored outright.
    transformed: bool,
    /// Bits naming the two-subset partition (5 in two-subset modes); 0 = one subset.
    partition_bits: usize,
    /// Bits per base endpoint channel; 0 marks an unused mode-table slot.
    endpoint_bits: usize,
    /// Bits per delta channel for R, G, B (transformed modes only); index matches channel.
    delta_bits: [usize; 3],
}

/// Mode table indexed by the block's 5-bit mode value (low 2 bits read first; 3 more bits read
/// only when bit 1 is set). Valid values: 0, 1, 2, 3, 6, 7, 10, 11, 14, 15, 18, 22, 26, 30.
/// Unused slots are zeroed (`endpoint_bits == 0`) and rejected by `bc6h`.
static BC6H_MODES: [Bc6hMode; 32] = [
    Bc6hMode {
        transformed: true,
        partition_bits: 5,
        endpoint_bits: 10,
        delta_bits: [5, 5, 5],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 5,
        endpoint_bits: 7,
        delta_bits: [6, 6, 6],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 5,
        endpoint_bits: 11,
        delta_bits: [5, 4, 4],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 10,
        delta_bits: [10, 10, 10],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 5,
        endpoint_bits: 11,
        delta_bits: [4, 5, 4],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 0,
        endpoint_bits: 11,
        delta_bits: [9, 9, 9],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 5,
        endpoint_bits: 11,
        delta_bits: [4, 4, 5],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 0,
        endpoint_bits: 12,
        delta_bits: [8, 8, 8],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 5,
        endpoint_bits: 9,
        delta_bits: [5, 5, 5],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 0,
        endpoint_bits: 16,
        delta_bits: [4, 4, 4],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 5,
        endpoint_bits: 8,
        delta_bits: [6, 5, 5],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 5,
        endpoint_bits: 8,
        delta_bits: [5, 6, 5],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: true,
        partition_bits: 5,
        endpoint_bits: 8,
        delta_bits: [5, 5, 6],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 5,
        endpoint_bits: 6,
        delta_bits: [6, 6, 6],
    },
    Bc6hMode {
        transformed: false,
        partition_bits: 0,
        endpoint_bits: 0,
        delta_bits: [0, 0, 0],
    },
];

/// Decode one BC6H block to sixteen linear-light RGB texels (f32 from half-float bits, NOT
/// tone-mapped; the caller applies the curve, `src/readers/dds_image.rs` via `tone_map`).
///
/// No output value is a display level: endpoints are quantised floats, interpolation produces
/// half-float bits per channel.
///
/// `signed` selects the variant: false = `BC6H_UF16` (unsigned endpoints/levels);
/// true = `BC6H_SF16` (endpoints are two's-complement numbers of `endpoint_bits`, arithmetic uses
/// `unquantize_signed`, negative results keep the half-float sign bit).
///
/// Invalid mode slot (`endpoint_bits == 0`), unmatched mode, or `block.len() != 16` returns a
/// zeroed block.
pub(super) fn bc6h(block: &[u8], signed: bool) -> [[f32; 3]; 16] {
    let Some(mut bits) = Bits::new(block) else {
        return [[0.0; 3]; 16];
    };

    // Mode field: 2 bits; bit 1 set means 3 more bits follow (high bits of the 5-bit mode value).
    let mut mode = bits.read(2) as usize;
    if mode & 2 != 0 {
        mode |= (bits.read(3) as usize) << 2;
    }

    // Unused table slot (a mode value no format mode names) decodes to zeros.
    let settings = &BC6H_MODES[mode];
    if settings.endpoint_bits == 0 {
        return [[0.0; 3]; 16];
    }

    let mut red = [0u16; 4];
    let mut green = [0u16; 4];
    let mut blue = [0u16; 4];

    // Endpoint fields are not a uniform table: each of the fourteen modes interleaves channels,
    // endpoint pairs and overflow bits differently, so the reads below follow the format's own
    // field order per mode.
    match mode {
        0 => {
            green[2] |= bits.read(1) << 4;
            blue[2] |= bits.read(1) << 4;
            blue[3] |= bits.read(1) << 4;
            red[0] |= bits.read(10);
            green[0] |= bits.read(10);
            blue[0] |= bits.read(10);
            red[1] |= bits.read(5);
            green[3] |= bits.read(1) << 4;
            green[2] |= bits.read(4);
            green[1] |= bits.read(5);
            blue[3] |= bits.read(1);
            green[3] |= bits.read(4);
            blue[1] |= bits.read(5);
            blue[3] |= bits.read(1) << 1;
            blue[2] |= bits.read(4);
            red[2] |= bits.read(5);
            blue[3] |= bits.read(1) << 2;
            red[3] |= bits.read(5);
            blue[3] |= bits.read(1) << 3;
        }
        1 => {
            green[2] |= bits.read(1) << 5;
            green[3] |= bits.read(1) << 4;
            green[3] |= bits.read(1) << 5;
            red[0] |= bits.read(7);
            blue[3] |= bits.read(1);
            blue[3] |= bits.read(1) << 1;
            blue[2] |= bits.read(1) << 4;
            green[0] |= bits.read(7);
            blue[2] |= bits.read(1) << 5;
            blue[3] |= bits.read(1) << 2;
            green[2] |= bits.read(1) << 4;
            blue[0] |= bits.read(7);
            blue[3] |= bits.read(1) << 3;
            blue[3] |= bits.read(1) << 5;
            blue[3] |= bits.read(1) << 4;
            red[1] |= bits.read(6);
            green[2] |= bits.read(4);
            green[1] |= bits.read(6);
            green[3] |= bits.read(4);
            blue[1] |= bits.read(6);
            blue[2] |= bits.read(4);
            red[2] |= bits.read(6);
            red[3] |= bits.read(6);
        }
        2 => {
            red[0] |= bits.read(10);
            green[0] |= bits.read(10);
            blue[0] |= bits.read(10);
            red[1] |= bits.read(5);
            red[0] |= bits.read(1) << 10;
            green[2] |= bits.read(4);
            green[1] |= bits.read(4);
            green[0] |= bits.read(1) << 10;
            blue[3] |= bits.read(1);
            green[3] |= bits.read(4);
            blue[1] |= bits.read(4);
            blue[0] |= bits.read(1) << 10;
            blue[3] |= bits.read(1) << 1;
            blue[2] |= bits.read(4);
            red[2] |= bits.read(5);
            blue[3] |= bits.read(1) << 2;
            red[3] |= bits.read(5);
            blue[3] |= bits.read(1) << 3;
        }
        3 => {
            red[0] |= bits.read(10);
            green[0] |= bits.read(10);
            blue[0] |= bits.read(10);
            red[1] |= bits.read(10);
            green[1] |= bits.read(10);
            blue[1] |= bits.read(10);
        }
        6 => {
            red[0] |= bits.read(10);
            green[0] |= bits.read(10);
            blue[0] |= bits.read(10);
            red[1] |= bits.read(4);
            red[0] |= bits.read(1) << 10;
            green[3] |= bits.read(1) << 4;
            green[2] |= bits.read(4);
            green[1] |= bits.read(5);
            green[0] |= bits.read(1) << 10;
            green[3] |= bits.read(4);
            blue[1] |= bits.read(4);
            blue[0] |= bits.read(1) << 10;
            blue[3] |= bits.read(1) << 1;
            blue[2] |= bits.read(4);
            red[2] |= bits.read(4);
            blue[3] |= bits.read(1);
            blue[3] |= bits.read(1) << 2;
            red[3] |= bits.read(4);
            green[2] |= bits.read(1) << 4;
            blue[3] |= bits.read(1) << 3;
        }
        7 => {
            red[0] |= bits.read(10);
            green[0] |= bits.read(10);
            blue[0] |= bits.read(10);
            red[1] |= bits.read(9);
            red[0] |= bits.read(1) << 10;
            green[1] |= bits.read(9);
            green[0] |= bits.read(1) << 10;
            blue[1] |= bits.read(9);
            blue[0] |= bits.read(1) << 10;
        }
        10 => {
            red[0] |= bits.read(10);
            green[0] |= bits.read(10);
            blue[0] |= bits.read(10);
            red[1] |= bits.read(4);
            red[0] |= bits.read(1) << 10;
            blue[2] |= bits.read(1) << 4;
            green[2] |= bits.read(4);
            green[1] |= bits.read(4);
            green[0] |= bits.read(1) << 10;
            blue[3] |= bits.read(1);
            green[3] |= bits.read(4);
            blue[1] |= bits.read(5);
            blue[0] |= bits.read(1) << 10;
            blue[2] |= bits.read(4);
            red[2] |= bits.read(4);
            blue[3] |= bits.read(1) << 1;
            blue[3] |= bits.read(1) << 2;
            red[3] |= bits.read(4);
            blue[3] |= bits.read(1) << 4;
            blue[3] |= bits.read(1) << 3;
        }
        11 => {
            red[0] |= bits.read(10);
            green[0] |= bits.read(10);
            blue[0] |= bits.read(10);
            red[1] |= bits.read(8);
            red[0] |= bits.read(1) << 11;
            red[0] |= bits.read(1) << 10;
            green[1] |= bits.read(8);
            green[0] |= bits.read(1) << 11;
            green[0] |= bits.read(1) << 10;
            blue[1] |= bits.read(8);
            blue[0] |= bits.read(1) << 11;
            blue[0] |= bits.read(1) << 10;
        }
        14 => {
            red[0] |= bits.read(9);
            blue[2] |= bits.read(1) << 4;
            green[0] |= bits.read(9);
            green[2] |= bits.read(1) << 4;
            blue[0] |= bits.read(9);
            blue[3] |= bits.read(1) << 4;
            red[1] |= bits.read(5);
            green[3] |= bits.read(1) << 4;
            green[2] |= bits.read(4);
            green[1] |= bits.read(5);
            blue[3] |= bits.read(1);
            green[3] |= bits.read(4);
            blue[1] |= bits.read(5);
            blue[3] |= bits.read(1) << 1;
            blue[2] |= bits.read(4);
            red[2] |= bits.read(5);
            blue[3] |= bits.read(1) << 2;
            red[3] |= bits.read(5);
            blue[3] |= bits.read(1) << 3;
        }
        15 => {
            red[0] |= bits.read(10);
            green[0] |= bits.read(10);
            blue[0] |= bits.read(10);
            red[1] |= bits.read(4);
            for shift in (10..16).rev() {
                red[0] |= bits.read(1) << shift;
            }
            green[1] |= bits.read(4);
            for shift in (10..16).rev() {
                green[0] |= bits.read(1) << shift;
            }
            blue[1] |= bits.read(4);
            for shift in (10..16).rev() {
                blue[0] |= bits.read(1) << shift;
            }
        }
        18 => {
            red[0] |= bits.read(8);
            green[3] |= bits.read(1) << 4;
            blue[2] |= bits.read(1) << 4;
            green[0] |= bits.read(8);
            blue[3] |= bits.read(1) << 2;
            green[2] |= bits.read(1) << 4;
            blue[0] |= bits.read(8);
            blue[3] |= bits.read(1) << 3;
            blue[3] |= bits.read(1) << 4;
            red[1] |= bits.read(6);
            green[2] |= bits.read(4);
            green[1] |= bits.read(5);
            blue[3] |= bits.read(1);
            green[3] |= bits.read(4);
            blue[1] |= bits.read(5);
            blue[3] |= bits.read(1) << 1;
            blue[2] |= bits.read(4);
            red[2] |= bits.read(6);
            red[3] |= bits.read(6);
        }
        22 => {
            red[0] |= bits.read(8);
            blue[3] |= bits.read(1);
            blue[2] |= bits.read(1) << 4;
            green[0] |= bits.read(8);
            green[2] |= bits.read(1) << 5;
            green[2] |= bits.read(1) << 4;
            blue[0] |= bits.read(8);
            green[3] |= bits.read(1) << 5;
            blue[3] |= bits.read(1) << 4;
            red[1] |= bits.read(5);
            green[3] |= bits.read(1) << 4;
            green[2] |= bits.read(4);
            green[1] |= bits.read(6);
            green[3] |= bits.read(4);
            blue[1] |= bits.read(5);
            blue[3] |= bits.read(1) << 1;
            blue[2] |= bits.read(4);
            red[2] |= bits.read(5);
            blue[3] |= bits.read(1) << 2;
            red[3] |= bits.read(5);
            blue[3] |= bits.read(1) << 3;
        }
        26 => {
            red[0] |= bits.read(8);
            blue[3] |= bits.read(1) << 1;
            blue[2] |= bits.read(1) << 4;
            green[0] |= bits.read(8);
            blue[2] |= bits.read(1) << 5;
            green[2] |= bits.read(1) << 4;
            blue[0] |= bits.read(8);
            blue[3] |= bits.read(1) << 5;
            blue[3] |= bits.read(1) << 4;
            red[1] |= bits.read(5);
            green[3] |= bits.read(1) << 4;
            green[2] |= bits.read(4);
            green[1] |= bits.read(5);
            blue[3] |= bits.read(1);
            green[3] |= bits.read(4);
            blue[1] |= bits.read(6);
            blue[2] |= bits.read(4);
            red[2] |= bits.read(5);
            blue[3] |= bits.read(1) << 2;
            red[3] |= bits.read(5);
            blue[3] |= bits.read(1) << 3;
        }
        30 => {
            red[0] |= bits.read(6);
            green[3] |= bits.read(1) << 4;
            blue[3] |= bits.read(1);
            blue[3] |= bits.read(1) << 1;
            blue[2] |= bits.read(1) << 4;
            green[0] |= bits.read(6);
            green[2] |= bits.read(1) << 5;
            blue[2] |= bits.read(1) << 5;
            blue[3] |= bits.read(1) << 2;
            green[2] |= bits.read(1) << 4;
            blue[0] |= bits.read(6);
            green[3] |= bits.read(1) << 5;
            blue[3] |= bits.read(1) << 3;
            blue[3] |= bits.read(1) << 5;
            blue[3] |= bits.read(1) << 4;
            red[1] |= bits.read(6);
            green[2] |= bits.read(4);
            green[1] |= bits.read(6);
            green[3] |= bits.read(4);
            blue[1] |= bits.read(6);
            blue[2] |= bits.read(4);
            red[2] |= bits.read(6);
            red[3] |= bits.read(6);
        }
        _ => return [[0.0; 3]; 16],
    }

    // In transformed modes, every endpoint after `[0]` is a signed delta from endpoint `[0]`
    // (not from its neighbour), sign-extended from `delta_bits[ch]`. The two non-transformed
    // modes (3 and 30) write every endpoint outright and skip this loop.
    let subsets = if settings.partition_bits != 0 { 2 } else { 1 };

    for endpoint in 1..subsets * 2 {
        if settings.transformed {
            red[endpoint] = sign_extend(red[endpoint], settings.delta_bits[0]);
            green[endpoint] = sign_extend(green[endpoint], settings.delta_bits[1]);
            blue[endpoint] = sign_extend(blue[endpoint], settings.delta_bits[2]);

            // Deltas are added to endpoint 0 in an `endpoint_bits`-wide field; carry past the top
            // wraps (masked), per the format.
            let mask = (1u32 << settings.endpoint_bits) - 1;

            red[endpoint] = ((red[endpoint] as u32 + red[0] as u32) & mask) as u16;
            green[endpoint] = ((green[endpoint] as u32 + green[0] as u32) & mask) as u16;
            blue[endpoint] = ((blue[endpoint] as u32 + blue[0] as u32) & mask) as u16;
        }
    }

    // `BC6H_SF16`: every endpoint (base endpoints and the wrapped sums above alike) is a
    // two's-complement number of `endpoint_bits`, so sign-extend all of them once here.
    if signed {
        for endpoint in 0..subsets * 2 {
            red[endpoint] = sign_extend(red[endpoint], settings.endpoint_bits);
            green[endpoint] = sign_extend(green[endpoint], settings.endpoint_bits);
            blue[endpoint] = sign_extend(blue[endpoint], settings.endpoint_bits);
        }
    }

    let mut red_value = [0i32; 4];
    let mut green_value = [0i32; 4];
    let mut blue_value = [0i32; 4];

    // Unquantize endpoints to the 16-bit interpolation domain (signed values for SF16).
    for endpoint in 0..subsets * 2 {
        if signed {
            red_value[endpoint] = unquantize_signed(red[endpoint], settings.endpoint_bits);
            green_value[endpoint] = unquantize_signed(green[endpoint], settings.endpoint_bits);
            blue_value[endpoint] = unquantize_signed(blue[endpoint], settings.endpoint_bits);
        } else {
            red_value[endpoint] = unquantize(red[endpoint], settings.endpoint_bits) as i32;
            green_value[endpoint] = unquantize(green[endpoint], settings.endpoint_bits) as i32;
            blue_value[endpoint] = unquantize(blue[endpoint], settings.endpoint_bits) as i32;
        }
    }

    // Bitstream order: mode bits, endpoint fields, then (for two-subset modes) the 5-bit
    // partition. Index width is 3 bits for two subsets, 4 bits for one; anchors omit their MSB
    // (implicitly 0) and weight lookup uses `FACTORS[width - 2]`.
    let partition = if settings.partition_bits != 0 {
        bits.read(5) as usize
    } else {
        0
    };
    let index_bits = if settings.partition_bits != 0 { 3 } else { 4 };
    let weights = &FACTORS[index_bits - 2];

    let mut texels = [[0.0f32; 3]; 16];
    for (index, texel) in texels.iter_mut().enumerate() {
        let (subset, anchor) = if settings.partition_bits != 0 {
            subset_of(2, partition, index)
        } else {
            (0, index == 0)
        };

        let weight = weights[bits.read(index_bits - usize::from(anchor)) as usize] as u32;
        let at = subset * 2;

        *texel = [
            completed(red_value[at], red_value[at + 1], weight, signed),
            completed(green_value[at], green_value[at + 1], weight, signed),
            completed(blue_value[at], blue_value[at + 1], weight, signed),
        ];
    }

    texels
}

/// Interpolate two unquantized endpoints by a 0..=64 weight and convert to half-float bit
/// pattern -> f32: `(first*(64-weight) + second*weight + 32) >> 6` in i32 (no overflow), then
/// `finish_unquantize` (variant-dependent) and `half_to_float`.
fn completed(first: i32, second: i32, weight: u32, signed: bool) -> f32 {
    let weight = weight as i32;
    let blended = (first * (64 - weight) + second * weight + 32) >> 6;

    half_to_float(finish_unquantize(blended, signed))
}

/// Sign-extend a `bits`-wide two's-complement value in `value` to 16 bits.
///
/// INVARIANT: `bits >= 1` (a shift of `bits - 1` underflows at 0) and `value` fits in `bits`
/// bits — every caller passes a field read or masked at that width.
fn sign_extend(value: u16, bits: usize) -> u16 {
    if bits >= 16 {
        return value;
    }

    let mask = 1u16 << (bits - 1);
    (value ^ mask).wrapping_sub(mask)
}

/// Unsigned endpoint of a `bits`-wide mode field -> 16-bit interpolation domain.
///
/// Scale-up by a power of two (not stretch): `bits >= 15` passes through; `0` stays 0; the
/// max field value maps to `u16::MAX`; all others `((value << 15) + 0x4000) >> (bits - 1)`.
fn unquantize(value: u16, bits: usize) -> u16 {
    if bits >= 15 {
        return value;
    }
    if value == 0 {
        return 0;
    }

    if value == (1u16 << bits) - 1 {
        return u16::MAX;
    }

    ((((value as u32) << 15) + 0x4000) >> (bits - 1)) as u16
}

/// Signed endpoint of a `bits`-wide mode field (already sign-extended to 16 bits) -> signed
/// 16-bit interpolation domain (`-0x7fff..=0x7fff`).
///
/// `bits >= 16` returns the i16 value. Otherwise magnitude scales by a power of two
/// (`((|v| << 15) + 0x4000) >> (bits - 1)`) and saturates at `0x7fff` for
/// `|v| >= 2^(bits-1) - 1` (covers both the width's most negative value, one step past the signed
/// channel range, and its largest positive). Sign is reapplied.
fn unquantize_signed(value: u16, bits: usize) -> i32 {
    if bits >= 16 {
        return value as i16 as i32;
    }

    let number = value as i16 as i32;
    let magnitude = number.unsigned_abs();

    let unquantized = if magnitude == 0 {
        0
    } else if magnitude >= (1 << (bits - 1)) - 1 {
        0x7fff
    } else {
        ((magnitude << 15) + 0x4000) >> (bits - 1)
    };

    if number < 0 {
        -(unquantized as i32)
    } else {
        unquantized as i32
    }
}

/// Final BC6H quantize step: interpolation result -> half-float bit pattern (decoded by
/// `half_to_float`).
///
/// Unsigned: `(max(value, 0) * 31) >> 6` (input up to 0xFFFF -> 0x7BFF = 65504, the largest finite
/// half). Signed: `(|value| * 31) >> 5`, with `0x8000` set when negative (|value| up to 0x7FFF ->
/// 0x7BFF). A negative signed result stays negative (the file's value); the preview's curve
/// handles drawing it (`src/readers/tone_map.rs`).
fn finish_unquantize(value: i32, signed: bool) -> u16 {
    if signed {
        let magnitude = (value.unsigned_abs() * 31) >> 5;

        if value < 0 {
            (magnitude as u16) | 0x8000
        } else {
            magnitude as u16
        }
    } else {
        ((value.max(0) as u32 * 31) >> 6) as u16
    }
}
