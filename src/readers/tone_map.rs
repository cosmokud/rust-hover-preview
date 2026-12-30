//! Tone mapping for light-valued pictures (`.exr`, Radiance `.hdr`, float textures): linear light
//! to display-encoded 8-bit levels.
//!
//! ORDER: exposure -> tone curve (`hdr_tone_map`) -> sRGB transfer (skipped for `Curve::Off`).
//! `ToneMap::encode` is the single per-sample entry point: `src/ui/preview_window/pixels.rs::tone_mapped_image`
//! applies it to `ImageRgb32F`/`ImageRgba32F` frames and `src/readers/dds_image.rs` to light texels.
//! Nothing is applied to pictures that already hold display levels (PNG, JPEG, BMP, ...):
//! `src/ui/preview_window/pixels.rs::tone_mapped_image` returns `None` for them and
//! `src/ui/preview_window/load.rs::sized_picture` leaves the picture untouched, because a second
//! transfer washes it out.
//!
//! UNIT: input is light (`1.0` = display white, `0.18` = mid grey); output is a level `0..=255`.
//! `hdr_exposure` is in stops (`linear * 2^exposure`; `sanitize_hdr_exposure` clamps to
//! `-10.0..=10.0`), `hdr_tone_map` names the curve (`reinhard` default via `DEFAULT_HDR_TONE_MAP`,
//! `srgb`, `aces`, `off`; `Curve::from_str` also accepts `none`/`clamp` as `off`). Both are
//! hand-edited `config.ini` keys read per call by `ToneMap::current`.
//!
//! WHY: the `image` crate's float-to-8-bit conversion is a bare clamp with no transfer: linear
//! `0.5` (light grey, sRGB level ~188) is drawn as `128`, and everything `>= 1.0` clips to white.
//! Reinhard `x / (1 + x)` maps `[0, inf)` into `[0, 1)` without clipping and keeps in-range values
//! nearly unchanged.

/// How a light-valued picture is brought down to 8-bit display levels.
#[derive(Clone, Copy)]
pub struct ToneMap {
    pub curve: Curve,
    /// Exposure shift applied before the curve.
    /// UNIT: stops (base-2 exponent: `linear * 2^exposure`); `0` = as held, `+1` = 2x brighter,
    /// `-1` = half.
    pub exposure: f32,
}

/// Tone curve selected by `hdr_tone_map`; applied after exposure, before the sRGB transfer.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Curve {
    /// Clamp to `0..=1` only: no curve and no transfer. Legacy behaviour; for pictures already
    /// graded for a display.
    Off,
    /// sRGB transfer alone; clips values above `1.0`.
    Srgb,
    /// `x / (1 + x)` then sRGB transfer; maps `[0, inf)` into `[0, 1)`, no clipping.
    Reinhard,
    /// ACES filmic curve then sRGB transfer: darker shadows, more saturated than `Reinhard`.
    Aces,
}

/// Setting spelling for `hdr_tone_map`, to and from `Curve`.
impl Curve {
    /// Parse `hdr_tone_map` text: trimmed, ASCII-lowercased.
    /// CONTRACT: `off`/`none`/`clamp` -> `Off`; unknown -> `None`.
    pub fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "off" | "none" | "clamp" => Some(Curve::Off),
            "srgb" => Some(Curve::Srgb),
            "reinhard" => Some(Curve::Reinhard),
            "aces" => Some(Curve::Aces),
            _ => None,
        }
    }

    /// Canonical `hdr_tone_map` spelling written back to `config.ini`.
    pub fn as_str(self) -> &'static str {
        match self {
            Curve::Off => "off",
            Curve::Srgb => "srgb",
            Curve::Reinhard => "reinhard",
            Curve::Aces => "aces",
        }
    }
}

impl ToneMap {
    /// Read `hdr_tone_map`/`hdr_exposure` from `CONFIG` on every call so edits apply on the next
    /// hover without a restart.
    /// CONTRACT: lock poisoned -> `DEFAULT_HDR_TONE_MAP` with exposure `0.0`; exposure is clamped
    /// by `sanitize_hdr_exposure`.
    pub fn current() -> Self {
        crate::CONFIG
            .lock()
            .map(|config| Self {
                curve: config.hdr_tone_map,
                exposure: crate::config::config::sanitize_hdr_exposure(config.hdr_exposure),
            })
            .unwrap_or(Self {
                curve: crate::config::config::DEFAULT_HDR_TONE_MAP,
                exposure: 0.0,
            })
    }

    /// Encode one linear-light sample as an 8-bit display level.
    /// CONTRACT: non-finite or negative input -> `0`; no panics; output `0..=255`.
    pub fn encode(&self, linear: f32) -> u8 {
        let exposed = if self.exposure == 0.0 {
            linear
        } else {
            linear * 2.0f32.powf(self.exposure)
        };

        // GOTCHA: non-finite exposed samples (NaN, +/-inf from a corrupt float channel) become
        // level 0 rather than propagating through the rest of the frame.
        let exposed = if exposed.is_finite() { exposed } else { 0.0 };

        let curved = match self.curve {
            // `Off` and `Srgb` apply no curve; `Off` also skips `encode_srgb` below.
            Curve::Off | Curve::Srgb => exposed,
            Curve::Reinhard => {
                let positive = exposed.max(0.0);
                positive / (1.0 + positive)
            }
            Curve::Aces => {
                const A: f32 = 2.51;
                const B: f32 = 0.03;
                const C: f32 = 2.43;
                const D: f32 = 0.59;
                const E: f32 = 0.14;

                let positive = exposed.max(0.0);
                ((positive * (A * positive + B)) / (positive * (C * positive + D) + E))
                    .clamp(0.0, 1.0)
            }
        };

        let level = match self.curve {
            Curve::Off => curved.clamp(0.0, 1.0),
            _ => encode_srgb(curved.clamp(0.0, 1.0)),
        };

        (level * 255.0 + 0.5) as u8
    }
}

/// sRGB transfer function (IEC 61966-2-1): linear segment `12.92 * x` up to `0.0031308`, then
/// `1.055 * x^(1/2.4) - 0.055`.
/// UNIT: input linear, output display level `0.0..=1.0` (caller scales to `0..=255`).
fn encode_srgb(linear: f32) -> f32 {
    if linear <= 0.003_130_8 {
        linear * 12.92
    } else {
        1.055 * linear.powf(1.0 / 2.4) - 0.055
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn curve_round_trips_and_aliases() {
        for curve in [Curve::Off, Curve::Srgb, Curve::Reinhard, Curve::Aces] {
            assert_eq!(Curve::from_str(curve.as_str()), Some(curve));
        }
        assert_eq!(Curve::from_str("NONE"), Some(Curve::Off));
        assert_eq!(Curve::from_str(" clamp "), Some(Curve::Off));
        assert_eq!(Curve::from_str("unknown"), None);
    }

    #[test]
    fn encode_handles_non_finite_negative_and_monotonic_hdr() {
        for curve in [Curve::Off, Curve::Srgb, Curve::Reinhard, Curve::Aces] {
            let tm = ToneMap {
                curve,
                exposure: 0.0,
            };
            assert_eq!(tm.encode(f32::NAN), 0);
            assert_eq!(tm.encode(f32::INFINITY), 0);
            assert_eq!(tm.encode(f32::NEG_INFINITY), 0);
            assert_eq!(tm.encode(-2.0), 0);
            assert_eq!(tm.encode(0.0), 0);
            assert!(tm.encode(0.5) <= tm.encode(1.0));
            assert!(tm.encode(1.0) <= tm.encode(10.0));
        }

        // Reinhard maps 1.0 -> 0.5 linear (~188 sRGB), never clips at 1.0, and approaches 255 at high radiance.
        let reinhard = ToneMap {
            curve: Curve::Reinhard,
            exposure: 0.0,
        };
        assert!((185..=190).contains(&reinhard.encode(1.0)));
        assert!(reinhard.encode(100.0) > reinhard.encode(1.0));

        // Positive exposure brightens; negative exposure darkens.
        let brighter = ToneMap {
            curve: Curve::Reinhard,
            exposure: 2.0,
        };
        let darker = ToneMap {
            curve: Curve::Reinhard,
            exposure: -2.0,
        };
        assert!(darker.encode(0.25) < reinhard.encode(0.25));
        assert!(reinhard.encode(0.25) < brighter.encode(0.25));
    }
}
