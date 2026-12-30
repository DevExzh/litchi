//! Round decimal digits before localizing the result. Rounding an f64
//! directly rounds 2.675 down and loses Writer's half-cent carry.

/// A sign and the unsigned decimal magnitude, including trailing zeroes.
pub(super) fn fixed(value: f64, places: usize) -> (bool, String) {
    let raw = value.abs().to_string();
    let (integer, fraction) = raw.split_once('.').unwrap_or((&raw, ""));
    let mut digits = String::with_capacity(integer.len() + places + 2);
    digits.push_str(integer);
    digits.push_str(fraction);
    // Writer formats fractional results to fifteen significant digits,
    // then pads to the number of places declared by the style.
    let end = integer.len() + places;
    let first = digits.bytes().take_while(|&b| b == b'0').count();
    let keep = if fraction.is_empty() {
        end
    } else {
        end.min(first + 15)
    };
    let round = digits.as_bytes().get(keep).is_some_and(|&d| d >= b'5');
    digits.truncate(keep);
    if round {
        let tail = digits.trim_end_matches('9').len();
        digits.truncate(tail);
        if let Some(digit) = digits.pop() {
            digits.push(char::from(digit as u8 + 1));
        } else {
            digits.push('1');
        }
        digits.extend(std::iter::repeat_n('0', end - tail));
    } else {
        digits.extend(std::iter::repeat_n('0', end.saturating_sub(digits.len())));
    }
    let negative = value < 0.0 && digits.bytes().any(|d| d != b'0');
    if places != 0 {
        digits.insert(digits.len() - places, '.');
    }
    (negative, digits)
}
