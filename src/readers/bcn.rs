//! Block-compressed texture formats (BC1-BC5, BC6H, BC7; BC4/BC5/BC6H also signed) and how one
//! 4x4 block becomes sixteen texels.
//!
//! A block-compressed format stores no pixels: each 4x4 block holds endpoints plus per-texel
//! index bits, so decoding is pure per-block arithmetic with no cross-block state, file I/O, or
//! decoder struct. `src/readers/dds_image.rs::decode_blocks` slices a level into
//! `Blocks::block_bytes()` blocks (8 or 16 bytes) and calls `Blocks::decode`.
//!
//! Formats (`Blocks`, 10 variants): BC1/BC2/BC3 = S3TC/DXT1/DXT3/DXT5 (two RGB565 endpoints,
//! 2-bit colour indices; BC2/BC3 prepend explicit/interpolated alpha blocks, 16 B/block); BC4/BC5
//! = 1/2-channel gradients (`Bc4Snorm`/`Bc5Snorm` read them as signed data); BC6H (`Bc6h`, signed
//! `Bc6hSf16`) = half-float light endpoints, signed range either side of zero, returned as
//! `Texels::Light` and tone-mapped by `src/readers/tone_map.rs::ToneMap::encode`; BC7 = 8 modes
//! chosen per block, 16 B/block (8 bpp; twice BC1's 4 bpp) with less banding than BC1.
//!
//! Tables (`bc7::FACTORS`, `bc7::subset_of`, `BC7_MODES`, 14-mode `BC6H_MODES` in 32 slots,
//! `block_formats::Bits` = LSB-first 128-bit stream) are transcribed from the Direct3D
//! block-compression spec. Correctness was checked bit-exactly against independent reference
//! decoders over random blocks (not visual similarity): BC7 matched two independent
//! implementations byte-for-byte over a 4k-block sample, and signed BC6H matched an independent
//! decoder over 400k random blocks across every mode; unsigned BC6H matched the reference
//! everywhere except the subnormal half range (values below the smallest normal half, below
//! 8-bit preview precision). Signed BC6H reuses the unsigned tables with signed endpoint
//! arithmetic and the half-float sign bit (`finish_unquantize`).
//!
//! Submodules: `block_formats` = BC1-BC5 + `Bits` + sample conversions re-exported here for
//! `src/readers/dds_image.rs`; `bc7` and `bc6h` hold their own mode/bit-layout tables.

mod bc6h;
mod bc7;
mod block_formats;

pub(crate) use block_formats::{
    half_to_float, snorm16_to_level, snorm8_to_level, wide_colour, widen_5, Blocks, Texels,
};

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn half_to_float_handles_zero_one_negative_and_specials() {
        assert_eq!(half_to_float(0x0000), 0.0);
        assert_eq!(half_to_float(0x3c00), 1.0);
        assert_eq!(half_to_float(0xbc00), -1.0);
        assert!((half_to_float(0x3800) - 0.5).abs() < 1e-6);
        assert!(half_to_float(0x7c00).is_infinite());
        assert!(half_to_float(0x7e00).is_nan());
    }

    #[test]
    fn snorm_and_widen_conversions_cover_extremes() {
        assert_eq!(snorm8_to_level(128), 0);
        assert_eq!(snorm8_to_level(129), 0);
        assert_eq!(snorm8_to_level(0), 128);
        assert_eq!(snorm8_to_level(127), 255);

        assert_eq!(snorm16_to_level(0x8000), 0);
        assert_eq!(snorm16_to_level(0), 128);
        assert_eq!(snorm16_to_level(0x7fff), 255);

        assert_eq!(widen_5(0), 0);
        assert_eq!(widen_5(31), 255);
        assert_eq!(wide_colour(0), [0, 0, 0, 255]);
        assert_eq!(wide_colour(u16::MAX), [255, 255, 255, 255]);
    }

    #[test]
    fn decode_block_sizes_and_solid_bc1_bc4_bc6h_bc7() {
        assert_eq!(Blocks::Bc1.block_bytes(), 8);
        assert_eq!(Blocks::Bc4.block_bytes(), 8);
        assert_eq!(Blocks::Bc7.block_bytes(), 16);
        assert_eq!(Blocks::Bc6h.block_bytes(), 16);

        // Solid white BC1 block: c0 = 0xffff, c1 = 0x0000, all indices = 0 (picks c0).
        let bc1_white = [0xff, 0xff, 0x00, 0x00, 0, 0, 0, 0];
        let Texels::Levels(rgba) = Blocks::Bc1.decode(&bc1_white) else {
            panic!("expected Levels");
        };
        for texel in rgba {
            assert_eq!(texel, [255, 255, 255, 255]);
        }

        // Solid max BC4 unsigned block: e0 = 255, e1 = 0, all indices = 0 (picks e0).
        let bc4_max = [255, 0, 0, 0, 0, 0, 0, 0];
        let Texels::Levels(rgba) = Blocks::Bc4.decode(&bc4_max) else {
            panic!("expected Levels");
        };
        for texel in rgba {
            assert_eq!(texel, [255, 255, 255, 255]);
        }

        // Zeroed BC6H (unsigned/signed) decodes to Light and zeroed BC7 to Levels, no panic.
        assert!(matches!(Blocks::Bc6h.decode(&[0u8; 16]), Texels::Light(_)));
        assert!(matches!(
            Blocks::Bc6hSf16.decode(&[0u8; 16]),
            Texels::Light(_)
        ));
        assert!(matches!(Blocks::Bc7.decode(&[0u8; 16]), Texels::Levels(_)));
    }
}
