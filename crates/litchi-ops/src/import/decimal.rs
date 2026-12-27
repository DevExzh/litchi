//! Compare decimal spellings without rounding them through binary64.

pub(crate) fn same_decimal(left: &str, right: &str) -> bool {
    if left == right {
        return true;
    }
    let (Some((a, ad)), Some((b, bd))) = (parts(left), parts(right)) else {
        return false;
    };
    a == b
        && ad
            .bytes()
            .filter(|&b| b != b'.')
            .eq(bd.bytes().filter(|&b| b != b'.'))
}

/// Sign, decimal power of the first significant digit, and mantissa with
/// insignificant zeros removed. Both signs of zero have one representation.
fn parts(token: &str) -> Option<((bool, i64), &str)> {
    let unsigned = token.strip_prefix(['+', '-']).unwrap_or(token);
    let (mantissa, exponent) = unsigned.split_once(['e', 'E']).unwrap_or((unsigned, "0"));
    let significant = mantissa.trim_matches(['.', '0']);
    if significant.is_empty() {
        return (!mantissa.is_empty()).then_some(((false, 0), ""));
    }
    let integer = mantissa.find('.').unwrap_or(mantissa.len());
    let leading = mantissa
        .bytes()
        .filter(|&b| b != b'.')
        .take_while(|&b| b == b'0')
        .count();
    let power = exponent
        .parse::<i64>()
        .ok()?
        .checked_add(integer as i64 - leading as i64 - 1)?;
    Some(((token.starts_with('-'), power), significant))
}

#[test]
fn equivalent_decimals_keep_the_original_spelling() {
    assert!(same_decimal("3", "+03.00"));
    assert!(same_decimal("-0.0050", "-5e-3"));
    assert!(same_decimal("-0.0", "0"));
    assert!(same_decimal(
        "12345678901234567890",
        "1234567890123456789e1"
    ));
    assert!(!same_decimal(
        "12345678901234567890",
        "12345678901234567891"
    ));
    assert!(!same_decimal("3", "-3"));
}
