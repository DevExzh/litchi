//! Lexical normalization shared by date setters, CSV input and worksheet edits.
use std::borrow::Cow;

/// Pad one-digit month, day and clock fields. Keep fractional seconds and
/// any zone intact for validation by the destination format.
pub fn padded(input: &str) -> Cow<'_, str> {
    let bytes = input.as_bytes();
    let (mut pos, separators): (usize, &[u8]) = if bytes.get(4) == Some(&b'-') {
        (5, b"-T::")
    } else if bytes.get(1) == Some(&b':') {
        (0, b"::")
    } else {
        return Cow::Borrowed(input);
    };
    let mut output = String::new();
    let mut start = 0;
    for field in 0..=separators.len() {
        if bytes.get(pos) == Some(&b' ') && bytes.get(pos + 1).is_some_and(u8::is_ascii_digit) {
            output.push_str(&input[start..pos]);
            pos += 1;
            start = pos;
        }
        if !bytes.get(pos).is_some_and(u8::is_ascii_digit) {
            break;
        }
        if bytes.get(pos + 1).is_some_and(u8::is_ascii_digit) {
            pos += 2;
        } else {
            output.push_str(&input[start..pos]);
            output.push('0');
            start = pos;
            pos += 1;
        }
        let Some(&separator) = separators.get(field) else {
            break;
        };
        if separator == b'T' && matches!(bytes.get(pos), Some(b' ' | b't')) {
            output.push_str(&input[start..pos]);
            output.push('T');
            start = pos + 1;
        } else if bytes.get(pos) != Some(&separator) {
            break;
        }
        pos += 1;
    }
    if input.ends_with('z') {
        output.push_str(&input[start..input.len() - 1]);
        output.push('Z');
        return Cow::Owned(output);
    }
    if output.is_empty() {
        Cow::Borrowed(input)
    } else {
        output.push_str(&input[start..]);
        Cow::Owned(output)
    }
}
