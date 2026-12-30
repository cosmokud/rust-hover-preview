//! BC7: eight modes of endpoints and indices, plus the format's tables — mode descriptors
//! (`BC7_MODES`), subset partitions (`PARTITIONS_2`, `PARTITIONS_3`), per-subset anchor texels
//! (`ANCHORS_2`, `ANCHORS_3`), and interpolation weights (`FACTORS`).
//!
//! XREF: `src/readers/bcn/bc6h.rs::bc6h` interpolates with the same `FACTORS` and calls
//! `subset_of` for two-subset partitions (BC6H reads 5 partition bits, entries 0..32), so
//! `FACTORS` and `subset_of` are kept here and shared.

use super::block_formats::Bits;

/// What one of BC7's eight modes is made of (one row of the format's mode table).
struct Bc7Mode {
    subsets: usize,
    partition_bits: usize,
    /// Bits naming the alpha/colour channel rotation (2 in modes 4 and 5, 0 elsewhere).
    rotation_bits: usize,
    /// Bits naming which index set colours take (1 in mode 4, 0 elsewhere).
    index_selection_bits: usize,
    colour_bits: usize,
    alpha_bits: usize,
    /// Whether each endpoint carries its own p-bit (low bit) — modes 0, 3, 6, 7.
    endpoint_pbits: bool,
    /// Whether the two endpoints of a subset share one p-bit — mode 1 only.
    shared_pbits: bool,
    /// Index width in bits for each index set: `[0]` = set 0; `[1]` = set 1, present only in
    /// modes 4 and 5 (0 elsewhere), where colour and alpha may read different index sets.
    index_bits: [usize; 2],
}

/// The eight modes, indexed by the number of leading zero bits before the mode's terminating
/// `1` bit (a block with eight leading zeros is the reserved pattern and decodes to zeros).
///
/// Format's own table: subsets, partition bits, rotation/index-selection bits, endpoint widths,
/// p-bit scheme, and index widths. Only mode 4 has an index-selection bit; modes 4 and 5 both
/// have two index sets (colour/alpha split) and a 2-bit rotation.
static BC7_MODES: [Bc7Mode; 8] = [
    Bc7Mode {
        subsets: 3,
        partition_bits: 4,
        rotation_bits: 0,
        index_selection_bits: 0,
        colour_bits: 4,
        alpha_bits: 0,
        endpoint_pbits: true,
        shared_pbits: false,
        index_bits: [3, 0],
    },
    Bc7Mode {
        subsets: 2,
        partition_bits: 6,
        rotation_bits: 0,
        index_selection_bits: 0,
        colour_bits: 6,
        alpha_bits: 0,
        endpoint_pbits: false,
        shared_pbits: true,
        index_bits: [3, 0],
    },
    Bc7Mode {
        subsets: 3,
        partition_bits: 6,
        rotation_bits: 0,
        index_selection_bits: 0,
        colour_bits: 5,
        alpha_bits: 0,
        endpoint_pbits: false,
        shared_pbits: false,
        index_bits: [2, 0],
    },
    Bc7Mode {
        subsets: 2,
        partition_bits: 6,
        rotation_bits: 0,
        index_selection_bits: 0,
        colour_bits: 7,
        alpha_bits: 0,
        endpoint_pbits: true,
        shared_pbits: false,
        index_bits: [2, 0],
    },
    Bc7Mode {
        subsets: 1,
        partition_bits: 0,
        rotation_bits: 2,
        index_selection_bits: 1,
        colour_bits: 5,
        alpha_bits: 6,
        endpoint_pbits: false,
        shared_pbits: false,
        index_bits: [2, 3],
    },
    Bc7Mode {
        subsets: 1,
        partition_bits: 0,
        rotation_bits: 2,
        index_selection_bits: 0,
        colour_bits: 7,
        alpha_bits: 8,
        endpoint_pbits: false,
        shared_pbits: false,
        index_bits: [2, 2],
    },
    Bc7Mode {
        subsets: 1,
        partition_bits: 0,
        rotation_bits: 0,
        index_selection_bits: 0,
        colour_bits: 7,
        alpha_bits: 7,
        endpoint_pbits: true,
        shared_pbits: false,
        index_bits: [4, 0],
    },
    Bc7Mode {
        subsets: 2,
        partition_bits: 6,
        rotation_bits: 0,
        index_selection_bits: 0,
        colour_bits: 5,
        alpha_bits: 5,
        endpoint_pbits: true,
        shared_pbits: false,
        index_bits: [2, 0],
    },
];

/// Interpolation weights out of 64 for a 2-, 3- or 4-bit index (`FACTORS[index_bits - 2]`);
/// unused trailing entries are 0. 0 = first endpoint, 64 = second endpoint. Shared with BC6H.
pub(super) static FACTORS: [[u8; 16]; 3] = [
    [0, 21, 43, 64, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
    [0, 9, 18, 27, 37, 46, 55, 64, 0, 0, 0, 0, 0, 0, 0, 0],
    [0, 4, 9, 13, 17, 21, 26, 30, 34, 38, 43, 47, 51, 55, 60, 64],
];

/// Two-subset partitions: one bit per texel (u16 bitmask), bit `i` of entry `n` = subset (0/1)
/// of texel `i` under partition `n`. BC7 two-subset modes read 6 partition bits (all 64 entries);
/// BC6H reads 5 bits (entries 0..32).
static PARTITIONS_2: [u16; 64] = [
    0xcccc, 0x8888, 0xeeee, 0xecc8, 0xc880, 0xfeec, 0xfec8, 0xec80, 0xc800, 0xffec, 0xfe80, 0xe800,
    0xffe8, 0xff00, 0xfff0, 0xf000, 0xf710, 0x008e, 0x7100, 0x08ce, 0x008c, 0x7310, 0x3100, 0x8cce,
    0x088c, 0x3110, 0x6666, 0x366c, 0x17e8, 0x0ff0, 0x718e, 0x399c, 0xaaaa, 0xf0f0, 0x5a5a, 0x33cc,
    0x3c3c, 0x55aa, 0x9696, 0xa55a, 0x73ce, 0x13c8, 0x324c, 0x3bdc, 0x6996, 0xc33c, 0x9966, 0x0660,
    0x0272, 0x04e4, 0x4e40, 0x2720, 0xc936, 0x936c, 0x39c6, 0x639c, 0x9336, 0x9cc6, 0x817e, 0xe718,
    0xccf0, 0x0fcc, 0x7744, 0xee22,
];

/// Three-subset partitions: two bits per texel (u32), bits `2*i..2*i+1` of entry `n` = subset
/// (0/1/2) of texel `i` under partition `n` (BC7 6-bit partition).
static PARTITIONS_3: [u32; 64] = [
    0xaa685050, 0x6a5a5040, 0x5a5a4200, 0x5450a0a8, 0xa5a50000, 0xa0a05050, 0x5555a0a0, 0x5a5a5050,
    0xaa550000, 0xaa555500, 0xaaaa5500, 0x90909090, 0x94949494, 0xa4a4a4a4, 0xa9a59450, 0x2a0a4250,
    0xa5945040, 0x0a425054, 0xa5a5a500, 0x55a0a0a0, 0xa8a85454, 0x6a6a4040, 0xa4a45000, 0x1a1a0500,
    0x0050a4a4, 0xaaa59090, 0x14696914, 0x69691400, 0xa08585a0, 0xaa821414, 0x50a4a450, 0x6a5a0200,
    0xa9a58000, 0x5090a0a8, 0xa8a09050, 0x24242424, 0x00aa5500, 0x24924924, 0x24499224, 0x50a50a50,
    0x500aa550, 0xaaaa4444, 0x66660000, 0xa5a0a5a0, 0x50a050a0, 0x69286928, 0x44aaaa44, 0x66666600,
    0xaa444444, 0x54a854a8, 0x95809580, 0x96969600, 0xa85454a8, 0x80959580, 0xaa141414, 0x96960000,
    0xaaaa1414, 0xa05050a0, 0xa0a5a5a0, 0x96000000, 0x40804080, 0xa9a8a9a8, 0xaaaaaa44, 0x2a4a5254,
];

/// Second-subset anchor texel per two-subset partition; an anchor's index omits its MSB.
/// Subset 0's anchor is always texel 0 (see `subset_of`).
static ANCHORS_2: [usize; 64] = [
    15, 15, 15, 15, 15, 15, 15, 15, 15, 15, 15, 15, 15, 15, 15, 15, 15, 2, 8, 2, 2, 8, 8, 15, 2, 8,
    2, 2, 8, 8, 2, 2, 15, 15, 6, 8, 2, 8, 15, 15, 2, 8, 2, 2, 2, 15, 15, 6, 6, 2, 6, 8, 15, 15, 2,
    2, 15, 15, 15, 15, 15, 2, 2, 15,
];

/// Anchors for subsets 1 and 2 of each three-subset partition (`[subset - 1][partition]`);
/// subset 0's anchor is always texel 0.
static ANCHORS_3: [[usize; 64]; 2] = [
    [
        3, 3, 15, 15, 8, 3, 15, 15, 8, 8, 6, 6, 6, 5, 3, 3, 3, 3, 8, 15, 3, 3, 6, 10, 5, 8, 8, 6,
        8, 5, 15, 15, 8, 15, 3, 5, 6, 10, 8, 15, 15, 3, 15, 5, 15, 15, 15, 15, 3, 15, 5, 5, 5, 8,
        5, 10, 5, 10, 8, 13, 15, 12, 3, 3,
    ],
    [
        15, 8, 8, 3, 15, 15, 3, 8, 15, 15, 15, 15, 15, 15, 15, 8, 15, 8, 15, 3, 15, 8, 15, 8, 3,
        15, 6, 10, 15, 15, 10, 8, 15, 3, 15, 10, 10, 8, 9, 10, 6, 15, 8, 15, 3, 6, 6, 8, 15, 3, 15,
        15, 15, 15, 15, 15, 15, 15, 15, 15, 3, 15, 15, 8,
    ],
];

/// Decode one BC7 block to sixteen RGBA8 texels.
///
/// Mode = number of leading zero bits before the terminating `1` bit (which is consumed). Eight
/// leading zeros (no `1` bit in the first byte) is the reserved pattern and decodes to transparent
/// black `[0, 0, 0, 0]`; a block that is not 16 bytes does too (`Bits::new`).
pub(super) fn bc7(block: &[u8]) -> [[u8; 4]; 16] {
    let Some(mut bits) = Bits::new(block) else {
        return [[0, 0, 0, 0]; 16];
    };

    let mut mode = 0usize;
    while mode < 8 && bits.read(1) == 0 {
        mode += 1;
    }
    if mode == 8 {
        return [[0, 0, 0, 0]; 16];
    }

    let settings = &BC7_MODES[mode];
    let parity_bits = if settings.endpoint_pbits {
        1
    } else {
        usize::from(settings.shared_pbits)
    };

    let partition = bits.read(settings.partition_bits) as usize;
    let rotation = bits.read(settings.rotation_bits) as usize;
    let index_selection = bits.read(settings.index_selection_bits) as usize;

    let mut red = [0u8; 6];
    let mut green = [0u8; 6];
    let mut blue = [0u8; 6];
    let mut alpha = [0xFFu8; 6];

    // Endpoints are stored channel-major: all subsets' R, then G, then B, then A (if present).
    // Each value is read without its low p-bit(s), hence shifted left by `parity_bits`.
    for subset in 0..settings.subsets {
        red[subset * 2] = (bits.read(settings.colour_bits) << parity_bits) as u8;
        red[subset * 2 + 1] = (bits.read(settings.colour_bits) << parity_bits) as u8;
    }
    for subset in 0..settings.subsets {
        green[subset * 2] = (bits.read(settings.colour_bits) << parity_bits) as u8;
        green[subset * 2 + 1] = (bits.read(settings.colour_bits) << parity_bits) as u8;
    }
    for subset in 0..settings.subsets {
        blue[subset * 2] = (bits.read(settings.colour_bits) << parity_bits) as u8;
        blue[subset * 2 + 1] = (bits.read(settings.colour_bits) << parity_bits) as u8;
    }
    if settings.alpha_bits > 0 {
        for subset in 0..settings.subsets {
            alpha[subset * 2] = (bits.read(settings.alpha_bits) << parity_bits) as u8;
            alpha[subset * 2 + 1] = (bits.read(settings.alpha_bits) << parity_bits) as u8;
        }
    }

    // P-bits are read after all endpoint fields and OR'ed in as the low bit of each endpoint's
    // `colour_bits + parity_bits`-wide value: one bit per endpoint (`endpoint_pbits`), or one
    // shared per subset (`shared_pbits`).
    if parity_bits > 0 {
        for subset in 0..settings.subsets {
            let first = bits.read(parity_bits) as u8;
            let second = if settings.shared_pbits {
                first
            } else {
                bits.read(parity_bits) as u8
            };

            for channel in [&mut red, &mut green, &mut blue, &mut alpha] {
                channel[subset * 2] |= first;
                channel[subset * 2 + 1] |= second;
            }
        }
    }

    // Widen each endpoint from its stored width (including p-bits) to 8 bits by repeating the
    // top bits (`widen`).
    let colour_bits = settings.colour_bits + parity_bits;
    for subset in 0..settings.subsets {
        for channel in [&mut red, &mut green, &mut blue] {
            channel[subset * 2] = widen(channel[subset * 2], colour_bits);
            channel[subset * 2 + 1] = widen(channel[subset * 2 + 1], colour_bits);
        }
    }
    if settings.alpha_bits > 0 {
        let bits_wide = settings.alpha_bits + parity_bits;
        for subset in 0..settings.subsets {
            alpha[subset * 2] = widen(alpha[subset * 2], bits_wide);
            alpha[subset * 2 + 1] = widen(alpha[subset * 2 + 1], bits_wide);
        }
    }

    // Indices are stored texel by texel as one continuous run; a mode's second index set (modes
    // 4 and 5) immediately follows the first. Per subset the first set occupies
    // `16 * index_bits[0] - 1` bits (anchor drops one MSB); the second run starts after all
    // subsets' first sets.
    let has_second_set = settings.index_bits[1] != 0;
    let first_weights = &FACTORS[settings.index_bits[0] - 2];
    let second_weights = &FACTORS[if has_second_set {
        settings.index_bits[1] - 2
    } else {
        settings.index_bits[0] - 2
    }];

    let mut first_offset = 0usize;
    let mut second_offset = settings.subsets * (16 * settings.index_bits[0] - 1);

    let mut texels = [[0u8; 4]; 16];
    for (index, texel) in texels.iter_mut().enumerate() {
        let (subset, anchor) = subset_of(settings.subsets, partition, index);

        // A subset's anchor stores its index one bit shorter: the omitted MSB is implicitly 0.
        let first_bits = settings.index_bits[0] - usize::from(anchor);
        let first = bits.peek(first_offset, first_bits) as usize;
        let second = if has_second_set {
            bits.peek(second_offset, settings.index_bits[1] - usize::from(anchor)) as usize
        } else {
            first
        };

        first_offset += first_bits;
        if has_second_set {
            second_offset += settings.index_bits[1] - usize::from(anchor);
        }

        // Index selection and weight table are separate: `index_selection` picks which index set
        // colour reads (0 = first, 1 = second, alpha gets the other); the weight table is always
        // `FACTORS[width - 2]` for the width that index was stored at.
        let (colour_index, colour_weights) = if index_selection == 0 {
            (first, first_weights)
        } else {
            (second, second_weights)
        };
        let (alpha_index, alpha_weights) = if index_selection == 0 {
            (second, second_weights)
        } else {
            (first, first_weights)
        };

        let colour_factor = colour_weights[colour_index] as u32;
        let alpha_factor = alpha_weights[alpha_index] as u32;

        let at = subset * 2;
        let mut colour = [
            blend(red[at], red[at + 1], colour_factor),
            blend(green[at], green[at + 1], colour_factor),
            blend(blue[at], blue[at + 1], colour_factor),
            blend(alpha[at], alpha[at + 1], alpha_factor),
        ];

        // Modes 4 and 5: rotation 1/2/3 swaps decoded alpha with R/G/B (the encoder stored alpha
        // in that colour channel).
        match rotation {
            1 => colour.swap(0, 3),
            2 => colour.swap(1, 3),
            3 => colour.swap(2, 3),
            _ => {}
        }

        *texel = colour;
    }

    texels
}

/// Which subset a texel is in and whether it is that subset's anchor (anchor = texel 0 for
/// subset 0, else the `PARTITIONS_*`/`ANCHORS_*` table lookup).
///
/// XREF: shared with `src/readers/bcn/bc6h.rs::bc6h`, which calls it with `subsets` 2 (3-bit
/// indices, 5-bit partition) or 1 (`_` arm: subset 0, anchor texel 0).
pub(super) fn subset_of(subsets: usize, partition: usize, index: usize) -> (usize, bool) {
    match subsets {
        2 => {
            let subset = ((PARTITIONS_2[partition] >> index) & 1) as usize;
            let anchor = if subset != 0 { ANCHORS_2[partition] } else { 0 };

            (subset, index == anchor)
        }
        3 => {
            let subset = ((PARTITIONS_3[partition] >> (2 * index)) & 3) as usize;
            let anchor = if subset != 0 {
                ANCHORS_3[subset - 1][partition]
            } else {
                0
            };

            (subset, index == anchor)
        }
        _ => (0, index == 0),
    }
}

/// Linear blend of two 8-bit endpoints by a 0..=64 weight (`FACTORS`), rounded
/// (`(a*(64-w) + b*w + 32) >> 6`); 64 = all of `second`.
fn blend(first: u8, second: u8, weight: u32) -> u8 {
    ((first as u32 * (64 - weight) + second as u32 * weight + 32) >> 6) as u8
}

/// Widen a `bits`-wide channel (`bits < 8`) to 8 bits by replicating high bits into the low
/// ones: 5-bit 31 -> 255, 5-bit 16 -> 132.
fn widen(value: u8, bits: usize) -> u8 {
    if bits >= 8 {
        return value;
    }

    let shifted = value << (8 - bits);
    shifted | (shifted >> bits)
}
