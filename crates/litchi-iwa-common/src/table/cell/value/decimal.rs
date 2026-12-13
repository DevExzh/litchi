//! Finite base-ten values with up to 34 significant digits.

use std::{fmt, str::FromStr};

/// A finite decimal128 number. Equivalent decimal spellings compare equal,
/// and the sign of zero is preserved.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct Decimal {
    // Keep the alignment of sparse table entries independent of u128.
    coefficient: [u8; 16],
    exponent: i16,
    negative: bool,
}

/// An invalid decimal spelling or a value that needs rounding.
#[derive(Debug, Clone, Copy, PartialEq, Eq, thiserror::Error)]
pub enum DecimalError {
    #[error("expected a decimal number")]
    Syntax,
    #[error("value is outside the exact decimal128 range or precision")]
    Range,
}

impl Decimal {
    /// Construct a signed coefficient times ten to the supplied power.
    pub fn new(
        negative: bool,
        mut coefficient: u128,
        mut exponent: i32,
    ) -> Result<Self, DecimalError> {
        if coefficient == 0 {
            exponent = 0;
        } else {
            while coefficient.is_multiple_of(10) && exponent < 6111 {
                coefficient /= 10;
                exponent += 1;
            }
            // An adjusted exponent up to 6144 fits by moving powers of ten
            // into the coefficient, provided all 34 digits still fit.
            if exponent > 6111 {
                let scale = 10u128
                    .checked_pow((exponent - 6111) as u32)
                    .ok_or(DecimalError::Range)?;
                coefficient = coefficient.checked_mul(scale).ok_or(DecimalError::Range)?;
                exponent = 6111;
            }
            if exponent < -6176 || coefficient >= 10u128.pow(34) {
                return Err(DecimalError::Range);
            }
        }
        Ok(Self {
            coefficient: coefficient.to_le_bytes(),
            exponent: exponent as i16,
            negative,
        })
    }

    #[must_use]
    pub const fn coefficient(self) -> u128 {
        u128::from_le_bytes(self.coefficient)
    }

    #[must_use]
    pub const fn exponent(self) -> i32 {
        self.exponent as i32
    }

    #[must_use]
    pub const fn is_sign_negative(self) -> bool {
        self.negative
    }

    /// Return a binary64 only when it represents the exact mathematical
    /// value. A shortest decimal spelling that happens to round-trip
    /// through binary64 is insufficient.
    #[must_use]
    pub fn exact_f64(self) -> Option<f64> {
        let coefficient = self.coefficient();
        let exponent = self.exponent();
        let magnitude = if exponent == 0 && coefficient <= 1 << 53 {
            coefficient as f64
        } else {
            // Factor out powers of two. The remaining odd significand
            // must fit in 53 bits, and a denominator may contain only twos.
            let twos = coefficient.trailing_zeros();
            let odd = coefficient >> twos;
            let fives = 5u128.checked_pow(exponent.unsigned_abs())?;
            let significand = if exponent < 0 {
                if !odd.is_multiple_of(fives) {
                    return None;
                }
                odd / fives
            } else {
                odd.checked_mul(fives)?
            };
            if significand >= 1 << 53 {
                return None;
            }
            // With a 34-digit coefficient the remaining power is in the
            // normal binary64 range whenever the factor of five fits.
            let power = exponent + twos as i32;
            significand as f64 * f64::from_bits(((1023 + power) as u64) << 52)
        };
        Some(if self.negative { -magnitude } else { magnitude })
    }

    /// Return the nearest binary64 if its shortest display spelling is
    /// the same decimal, including signed zero. This is the admission rule
    /// for newly parsed formula literals. Use [`Self::exact_f64`] for mathematical equality.
    #[must_use]
    pub fn roundtrip_f64(self) -> Option<f64> {
        // Every decimal with up to fifteen significant digits in the normal
        // range survives a binary64 round trip. Avoid formatting common cells.
        let value = self.nearest_f64()?;
        if self.coefficient() < 1_000_000_000_000_000 && (-307..=292).contains(&self.exponent()) {
            return Some(value);
        }
        (Self::from_shortest_f64(value)? == self).then_some(value)
    }

    /// The decimal spelled by the shortest display of a finite binary64
    /// number, including the sign of zero. This matches [`Self::roundtrip_f64`].
    /// Native file encoders may choose the other shortest spelling at a tie.
    #[must_use]
    pub fn from_shortest_f64(value: f64) -> Option<Self> {
        use std::io::Write as _;
        if !value.is_finite() {
            return None;
        }
        // LowerExp and Display choose the same shortest digits. Scientific
        // notation bounds the buffer even at the binary64 exponent limits.
        let mut bytes = [0u8; 32];
        let mut out = std::io::Cursor::new(&mut bytes[..]);
        write!(out, "{value:e}").ok()?;
        let count = out.position() as usize;
        std::str::from_utf8(&bytes[..count]).ok()?.parse().ok()
    }

    /// Compare mathematical values, treating both signs of zero as equal.
    #[must_use]
    pub fn numeric_cmp(self, other: Self) -> std::cmp::Ordering {
        use std::cmp::Ordering;
        let (a, b) = (self.coefficient(), other.coefficient());
        if a == 0 && b == 0 {
            return Ordering::Equal;
        }
        if self.negative != other.negative {
            return other.negative.cmp(&self.negative);
        }
        let order = if a == 0 || b == 0 {
            a.cmp(&b)
        } else {
            let (da, db) = (a.ilog10(), b.ilog10());
            (self.exponent() + da as i32)
                .cmp(&(other.exponent() + db as i32))
                .then_with(|| {
                    // Align to the longer coefficient, never over 34 digits.
                    let width = da.max(db);
                    (a * 10u128.pow(width - da)).cmp(&(b * 10u128.pow(width - db)))
                })
        };
        if self.negative {
            order.reverse()
        } else {
            order
        }
    }

    /// The nearest binary64 value, or `None` on overflow. A tiny nonzero
    /// decimal may round to signed zero.
    #[must_use]
    pub fn to_f64_lossy(self) -> Option<f64> {
        self.nearest_f64()
    }

    fn nearest_f64(self) -> Option<f64> {
        use std::io::Write as _;
        let coefficient = self.coefficient();
        let exponent = self.exponent();
        // Both operands are exact in this range. Divide by an integer
        // power instead of multiplying by a rounded reciprocal.
        let magnitude = if coefficient <= 1u128 << 53 && (-19..=19).contains(&exponent) {
            let scale = 10u64.pow(exponent.unsigned_abs()) as f64;
            if exponent < 0 {
                coefficient as f64 / scale
            } else {
                coefficient as f64 * scale
            }
        } else {
            let mut buffer = [0_u8; 40];
            let mut out = std::io::Cursor::new(&mut buffer[..]);
            write!(out, "{coefficient}e{exponent}").ok()?;
            let len = out.position() as usize;
            std::str::from_utf8(&buffer[..len])
                .ok()?
                .parse::<f64>()
                .ok()?
        };
        magnitude
            .is_finite()
            .then_some(if self.negative { -magnitude } else { magnitude })
    }
}

impl FromStr for Decimal {
    type Err = DecimalError;

    fn from_str(text: &str) -> Result<Self, Self::Err> {
        let negative = text.starts_with('-');
        let text = text.strip_prefix(['-', '+']).unwrap_or(text);
        let (mantissa, exponent) = text
            .split_once(['e', 'E'])
            .map_or((text, "0"), |parts| parts);
        let mut coefficient = 0u128;
        let mut point = false;
        let mut digits = false;
        let mut fraction = 0i32;
        let mut pending = 0i32;
        for b in mantissa.bytes() {
            if b == b'.' && !point {
                point = true;
                continue;
            }
            if !b.is_ascii_digit() {
                return Err(DecimalError::Syntax);
            }
            digits = true;
            if point {
                fraction = fraction.saturating_add(1);
            }
            if b == b'0' {
                if coefficient != 0 {
                    pending = pending.saturating_add(1);
                }
                continue;
            }
            // Delay trailing zeros so arbitrarily long powers of ten never
            // require a large coefficient buffer.
            if pending > 33 {
                return Err(DecimalError::Range);
            }
            coefficient = coefficient
                .checked_mul(10u128.pow(pending as u32 + 1))
                .and_then(|v| v.checked_add(u128::from(b - b'0')))
                .filter(|v| *v < 10u128.pow(34))
                .ok_or(DecimalError::Range)?;
            pending = 0;
        }
        if !digits {
            return Err(DecimalError::Syntax);
        }
        let explicit = exponent.parse::<i32>().map_err(|err| match err.kind() {
            std::num::IntErrorKind::PosOverflow | std::num::IntErrorKind::NegOverflow => {
                DecimalError::Range
            },
            _ => DecimalError::Syntax,
        })?;
        Self::new(
            negative,
            coefficient,
            explicit.saturating_add(pending - fraction),
        )
    }
}

impl fmt::Display for Decimal {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let c = self.coefficient();
        let e = self.exponent();
        if self.negative {
            f.write_str("-")?;
        }
        if e == 0 {
            return write!(f, "{c}");
        }
        if e > 0 && e + (c.ilog10() as i32) < 34 {
            return write!(f, "{}", c * 10u128.pow(e as u32));
        }
        if (-34..0).contains(&e) {
            let scale = 10u128.pow(e.unsigned_abs());
            return write!(
                f,
                "{}.{:0width$}",
                c / scale,
                c % scale,
                width = e.unsigned_abs() as usize
            );
        }
        write!(f, "{c}e{e}")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn exact_projection_checks_the_significand_and_denominator() {
        for text in [
            "0",
            "-0",
            "0.125",
            "1.5",
            "9007199254740992",
            "9007199254740994",
            "1000000000000000128",
            "1e22",
            "123456789012345.125",
            "1000000000000000.25",
        ] {
            let value: Decimal = text.parse().unwrap();
            assert_eq!(
                value.exact_f64().unwrap().to_bits(),
                text.parse::<f64>().unwrap().to_bits(),
                "{text}"
            );
        }
        for text in [
            "0.1",
            "0.3",
            "1e-400",
            "-1e-6176",
            "1e6144",
            "9007199254740993",
            "1000000000000000100",
            "1e23",
            "123456789012345.1",
            "900719925474099.1",
        ] {
            assert_eq!(text.parse::<Decimal>().unwrap().exact_f64(), None, "{text}");
        }
    }

    #[test]
    fn shortest_binary64_spelling_governs_formula_admission() {
        for text in [
            "0.1",
            "0.2",
            "0.3",
            "0.3333333333333333",
            "1.5",
            "2.675",
            "123.45",
            "1e-300",
            "1.7976931348623157e308",
            "-0.0",
            "5e-324",
            "1.2300e+2",
            "1000000000000000100",
            "1e23",
            "123456789012345.1",
            "900719925474099.1",
        ] {
            let value = text.parse::<Decimal>().unwrap();
            let number = value.roundtrip_f64().unwrap();
            assert_eq!(
                number.to_bits(),
                text.parse::<f64>().unwrap().to_bits(),
                "{text}"
            );
            assert_eq!(number.to_string().parse(), Ok(value), "{text}");
        }
        for text in [
            "9007199254740993",
            "1234567890123456789012345678901234",
            "123456789012345.12",
            "1e-400",
            "-1e-400",
            "1e400",
            "1e-324",
        ] {
            assert_eq!(
                text.parse::<Decimal>().unwrap().roundtrip_f64(),
                None,
                "{text}"
            );
        }
    }

    #[test]
    fn orders_signed_decimal_magnitudes_without_binary64() {
        let values = [
            "-1e6144",
            "-1.1",
            "-1",
            "-1e-6176",
            "-0",
            "1e-6176",
            "1e-400",
            "0.1",
            "0.11",
            "1",
            "1.01",
            "1e23",
            "9999999999999999999999999999999999e6111",
        ];
        for (i, a) in values.iter().enumerate() {
            for (j, b) in values.iter().enumerate() {
                assert_eq!(
                    a.parse::<Decimal>()
                        .unwrap()
                        .numeric_cmp(b.parse().unwrap()),
                    i.cmp(&j)
                );
            }
        }
        assert!(
            "0".parse::<Decimal>()
                .unwrap()
                .numeric_cmp("-0".parse().unwrap())
                .is_eq()
        );
    }

    #[test]
    fn normalization_uses_all_available_exponent_and_coefficient_digits() {
        for (spelling, canonical) in [
            ("+.1000", "0.1"),
            ("-0e-400", "-0"),
            ("001.200e+3", "1200"),
            ("10e-6177", "1e-6176"),
            ("1e6144", "1000000000000000000000000000000000e6111"),
        ] {
            let value = spelling.parse::<Decimal>().unwrap();
            assert_eq!(value.to_string(), canonical);
            assert_eq!(canonical.parse(), Ok(value));
        }
        for spelling in [
            "1e6145",
            "1e-6177",
            "99999999999999999999999999999999999",
            "1e9999999999999999",
        ] {
            assert_eq!(spelling.parse::<Decimal>(), Err(DecimalError::Range));
        }
        for spelling in ["", ".", "1..2", "1e+", "..2", " true", "-", "1e-1e-1"] {
            assert_eq!(spelling.parse::<Decimal>(), Err(DecimalError::Syntax));
        }
    }
}
