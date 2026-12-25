use super::{
    DECIMAL128_COEFFICIENT_BITS, DECIMAL128_EXPONENT_BIAS, DECIMAL128_SIGN_BIT, DecodeError,
    InvalidReason, malformed,
};

pub(super) fn formula_decimal128_parts(value: f64) -> Result<(u64, u64), DecodeError> {
    if !value.is_finite() {
        return Err(DecodeError::invalid(InvalidReason::InvalidScalar));
    }
    let magnitude = value.abs();
    let mut buffer = ryu::Buffer::new();
    let spelling = if magnitude == 0.0 {
        "0"
    } else {
        buffer.format_finite(magnitude)
    };
    let (mantissa, explicit) = spelling
        .split_once(['e', 'E'])
        .map_or((spelling, 0), |(mantissa, exponent)| {
            (mantissa, exponent.parse::<i32>().unwrap_or(i32::MIN))
        });
    if explicit == i32::MIN {
        return Err(DecodeError::invalid(InvalidReason::InvalidScalar));
    }
    let fractional = mantissa
        .split_once('.')
        .map_or(0usize, |(_, value)| value.len());
    let mut coefficient = 0u128;
    let mut trailing = 0i32;
    for byte in mantissa.bytes() {
        if byte == b'.' {
            continue;
        }
        let digit = byte
            .checked_sub(b'0')
            .filter(|digit| *digit <= 9)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::InvalidScalar))?;
        coefficient = coefficient
            .checked_mul(10)
            .and_then(|value| value.checked_add(u128::from(digit)))
            .ok_or_else(malformed)?;
        trailing = if digit == 0 {
            trailing.checked_add(1).ok_or_else(malformed)?
        } else {
            0
        };
    }
    if coefficient == 0 {
        trailing = 0;
    } else {
        for _ in 0..trailing {
            coefficient /= 10;
        }
    }
    if coefficient >= (1u128 << DECIMAL128_COEFFICIENT_BITS) {
        return Err(DecodeError::invalid(InvalidReason::InvalidScalar));
    }
    let exponent = explicit
        .checked_sub(i32::try_from(fractional).map_err(|_error| malformed())?)
        .and_then(|value| value.checked_add(trailing))
        .ok_or_else(malformed)?;
    let biased = exponent
        .checked_add(DECIMAL128_EXPONENT_BIAS)
        .filter(|value| (0..=0x3fff).contains(value))
        .ok_or_else(|| DecodeError::invalid(InvalidReason::InvalidScalar))?;
    let encoded = coefficient
        | (u128::try_from(biased).map_err(|_error| malformed())? << DECIMAL128_COEFFICIENT_BITS);
    let encoded = if value.is_sign_negative() {
        encoded | (1u128 << DECIMAL128_SIGN_BIT)
    } else {
        encoded
    };
    Ok((encoded as u64, (encoded >> 64) as u64))
}

/// Numbers can keep trailing decimal zeros in the coefficient. For example,
/// the literal 100 is stored as 100 × 10^0, while our writer emits 1 × 10^2.
/// Compare the exact decimals so rounding to binary64 cannot mask a mismatch.
pub(super) fn matches_formula_decimal(value: f64, low: u64, high: u64) -> bool {
    let Ok((expected_low, expected_high)) = formula_decimal128_parts(value) else {
        return false;
    };
    if (low, high) == (expected_low, expected_high) {
        return true;
    }
    const SIGN: u128 = 1 << DECIMAL128_SIGN_BIT;
    const COEFFICIENT: u128 = (1 << DECIMAL128_COEFFICIENT_BITS) - 1;
    let actual = u128::from(low) | (u128::from(high) << 64);
    let expected = u128::from(expected_low) | (u128::from(expected_high) << 64);
    let mut coefficient = actual & COEFFICIENT;
    let mut biased = (actual & !SIGN) >> DECIMAL128_COEFFICIENT_BITS;
    // Finite decimal128 has at most 34 digits and biased exponents 0..=12287.
    if (actual ^ expected) & SIGN != 0 || coefficient >= 10_u128.pow(34) || biased > 12_287 {
        return false;
    }
    if coefficient == 0 {
        return expected & COEFFICIENT == 0;
    }
    while coefficient.is_multiple_of(10) {
        coefficient /= 10;
        biased += 1;
    }
    coefficient == expected & COEFFICIENT
        && biased == (expected & !SIGN) >> DECIMAL128_COEFFICIENT_BITS
}
