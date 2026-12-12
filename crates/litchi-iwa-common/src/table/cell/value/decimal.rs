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

    /// The nearest binary64 value, or `None` on overflow. A tiny nonzero
    /// decimal may round to signed zero.
    #[must_use]
    pub fn as_f64(self) -> Option<f64> {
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
