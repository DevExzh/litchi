//! Hexadecimal decoding with the shared byte kernels.

use crate::{Error, Result};

/// Decode hexadecimal bytes, ignoring Unicode whitespace.
///
/// # Errors
///
/// Returns a parse error for odd byte counts or invalid characters.
///
/// # Examples
///
/// ```
/// assert_eq!(litchi_core::hex::decode("48 69").unwrap(), b"Hi");
/// ```
#[inline]
pub fn decode(hex_str: &str) -> Result<Vec<u8>> {
    let cleaned: String;
    let input = if hex_str.contains(char::is_whitespace) {
        cleaned = hex_str.chars().filter(|c| !c.is_whitespace()).collect();
        cleaned.as_bytes()
    } else {
        hex_str.as_bytes()
    };
    let (pairs, tail) = input.as_chunks::<2>();
    if !tail.is_empty() {
        return Err(Error::ParseError(
            "Hex data must have even number of characters".to_string(),
        ));
    }
    litchi_simd::fmt::decode_pairs(pairs).map_err(|litchi_simd::fmt::InvalidHex(index)| {
        Error::ParseError(format!(
            "Invalid hex character: '{}'",
            char::from(input[index])
        ))
    })
}

#[cfg(test)]
mod tests {
    #![allow(
        clippy::unwrap_used,
        clippy::expect_used,
        reason = "test assertions panic by design"
    )]

    use super::*;

    #[test]
    fn test_decode_basic() {
        let hex = "48656C6C6F"; // "Hello"
        let decoded = decode(hex).unwrap();
        assert_eq!(decoded, b"Hello");
    }

    #[test]
    fn test_decode_with_whitespace() {
        let hex = "48 65 6C 6C 6F"; // "Hello" with spaces
        let decoded = decode(hex).unwrap();
        assert_eq!(decoded, b"Hello");
    }

    #[test]
    fn test_decode_lowercase() {
        let hex = "48656c6c6f"; // "Hello" with lowercase hex
        let decoded = decode(hex).unwrap();
        assert_eq!(decoded, b"Hello");
    }

    #[test]
    fn test_decode_mixed_case() {
        let hex = "48656C6c6F"; // Mixed case
        let decoded = decode(hex).unwrap();
        assert_eq!(decoded, b"Hello");
    }

    #[test]
    fn test_decode_empty() {
        let hex = "";
        let decoded = decode(hex).unwrap();
        assert_eq!(decoded, b"");
    }

    #[test]
    fn test_decode_invalid_length() {
        let hex = "48656C6C6"; // Odd number of characters
        assert!(decode(hex).is_err());
    }

    #[test]
    fn test_decode_invalid_char() {
        let hex = "48656C6C6Z"; // Invalid character 'Z'
        assert!(decode(hex).is_err());
    }

    #[test]
    fn test_decode_large() {
        // Test with larger data to trigger SIMD paths
        let hex = "48656C6C6F576F726C64".repeat(100); // "HelloWorld" repeated
        let decoded = decode(&hex).unwrap();
        let expected = b"HelloWorld".repeat(100);
        assert_eq!(decoded, expected);
    }

    #[test]
    fn hex_blocks_report_the_first_invalid_digit() {
        assert_eq!(decode(&"10".repeat(32)).unwrap(), [0x10; 32]);
        for input in [
            "0g".repeat(32),
            "10".repeat(32) + "0g",
            "1g\u{2003}0?".repeat(32),
        ] {
            assert!(
                matches!(decode(&input), Err(Error::ParseError(s)) if s == "Invalid hex character: 'g'")
            );
        }
    }

    #[test]
    fn whitespace_and_error_order() {
        assert_eq!(decode("4\u{2003}1\nE9").unwrap(), [0x41, 0xe9]);
        assert!(
            matches!(decode("Z Z 1"), Err(Error::ParseError(s)) if s == "Hex data must have even number of characters")
        );
        assert!(
            matches!(decode("z0A?"), Err(Error::ParseError(s)) if s == "Invalid hex character: 'z'")
        );
    }
}
