//! Measurement unit mapping.
//!
//! OOXML DrawingML measures in EMUs, WordprocessingML and BIFF in twips,
//! PowerPoint binary records in master units (576 per inch), and fonts in
//! half-points or twentieths of a point.

/// EMUs per inch.
pub(crate) const EMU_PER_INCH: i64 = 914_400;
/// EMUs per point.
pub(crate) const EMU_PER_POINT: i64 = 12_700;
/// EMUs per twip (twentieth of a point).
pub(crate) const EMU_PER_TWIP: i64 = 635;
/// PowerPoint binary master units per inch.
pub(crate) const MASTER_UNITS_PER_INCH: i64 = 576;

/// A converted measurement and whether it had to be rounded.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Rounded {
    /// The converted value.
    pub(crate) value: i64,
    /// Whether the source value was not an exact multiple of the target unit.
    pub(crate) rounded: bool,
}

/// Divides rounding half away from zero, reporting inexactness.
const fn divide(numerator: i64, denominator: i64) -> Rounded {
    let quotient = numerator / denominator;
    let remainder = numerator % denominator;
    let rounded = remainder != 0;
    let value = if remainder.unsigned_abs() * 2 >= denominator.unsigned_abs() {
        if (numerator < 0) == (denominator < 0) {
            quotient + 1
        } else {
            quotient - 1
        }
    } else {
        quotient
    };
    Rounded { value, rounded }
}

/// Twips to EMUs; exact.
pub(crate) const fn twips_to_emu(twips: i64) -> i64 {
    twips.saturating_mul(EMU_PER_TWIP)
}

/// EMUs to twips.
pub(crate) const fn emu_to_twips(emu: i64) -> Rounded {
    divide(emu, EMU_PER_TWIP)
}

/// Points to EMUs; exact.
pub(crate) const fn points_to_emu(points: i64) -> i64 {
    points.saturating_mul(EMU_PER_POINT)
}

/// PowerPoint master units to EMUs. One master unit is 1587.5 EMUs, so an
/// odd count rounds.
pub(crate) const fn master_to_emu(master: i64) -> Rounded {
    divide(master.saturating_mul(EMU_PER_INCH), MASTER_UNITS_PER_INCH)
}

/// EMUs to PowerPoint master units.
pub(crate) const fn emu_to_master(emu: i64) -> Rounded {
    divide(emu.saturating_mul(MASTER_UNITS_PER_INCH), EMU_PER_INCH)
}

/// Half-points (DOC and DOCX font sizes) to twentieths of a point (BIFF font
/// heights); exact.
pub(crate) const fn half_points_to_twips(half_points: i64) -> i64 {
    half_points.saturating_mul(10)
}

/// Twentieths of a point to half-points.
pub(crate) const fn twips_to_half_points(twips: i64) -> Rounded {
    divide(twips, 10)
}

/// Hundredths of a point (DrawingML font sizes) to half-points.
pub(crate) const fn centipoints_to_half_points(centipoints: i64) -> Rounded {
    divide(centipoints, 50)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn round_trips_and_rounding() {
        assert_eq!(twips_to_emu(1440), EMU_PER_INCH);
        assert_eq!(
            emu_to_twips(EMU_PER_INCH),
            Rounded {
                value: 1440,
                rounded: false
            }
        );
        assert_eq!(
            emu_to_twips(318),
            Rounded {
                value: 1,
                rounded: true
            }
        );
        assert_eq!(
            emu_to_twips(-318),
            Rounded {
                value: -1,
                rounded: true
            }
        );
        assert_eq!(
            master_to_emu(576),
            Rounded {
                value: EMU_PER_INCH,
                rounded: false
            }
        );
        assert_eq!(
            master_to_emu(1),
            Rounded {
                value: 1588,
                rounded: true
            }
        );
        assert_eq!(
            emu_to_master(EMU_PER_INCH),
            Rounded {
                value: 576,
                rounded: false
            }
        );
        assert_eq!(points_to_emu(1), EMU_PER_POINT);
        assert_eq!(half_points_to_twips(24), 240);
        assert_eq!(
            twips_to_half_points(240),
            Rounded {
                value: 24,
                rounded: false
            }
        );
        assert_eq!(
            centipoints_to_half_points(1200),
            Rounded {
                value: 24,
                rounded: false
            }
        );
    }
}
