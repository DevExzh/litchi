//! Round decimal digits before localizing the result. Rounding an f64
//! directly rounds 2.675 down and loses Writer's half-cent carry.

/// A sign and the unsigned decimal magnitude, including trailing zeroes.
pub(super) fn fixed(value: f64, places: usize) -> (bool, String) {
    let raw = value.abs().to_string();
    let (integer, fraction) = raw.split_once('.').unwrap_or((&raw, ""));
    let mut digits = String::with_capacity(integer.len() + places + 2);
    digits.push_str(integer);
    digits.push_str(&fraction[..places.min(fraction.len())]);
    if fraction.as_bytes().get(places).is_some_and(|&d| d >= b'5') {
        let tail = digits.trim_end_matches('9').len();
        digits.truncate(tail);
        if let Some(digit) = digits.pop() {
            digits.push(char::from(digit as u8 + 1));
        } else {
            digits.push('1');
        }
        digits.extend(std::iter::repeat_n('0', integer.len() + places - tail));
    } else {
        digits.extend(std::iter::repeat_n(
            '0',
            places.saturating_sub(fraction.len()),
        ));
    }
    let negative = value < 0.0 && digits.bytes().any(|d| d != b'0');
    if places != 0 {
        digits.insert(digits.len() - places, '.');
    }
    (negative, digits)
}
