//! Hexadecimal encoding and decoding for shared byte buffers.

use alloc::string::String;
use alloc::vec::Vec;

/// Encode a byte slice as uppercase hexadecimal.
#[macro_export]
macro_rules! hex_fmt {
    ($bytes:expr) => {
        $crate::fmt::hex_encode($bytes)
    };
}

/// Encode a byte slice as lowercase hexadecimal.
#[macro_export]
macro_rules! hex_fmt_lower {
    ($bytes:expr) => {
        $crate::fmt::hex_encode_lower($bytes)
    };
}

/// Lookup table for converting nibbles (0-15) to ASCII hex characters (0-9, A-F)
///
/// This is used by scalar and some SIMD implementations.
const HEX_CHARS: &[u8; 16] = b"0123456789ABCDEF";

/// Lookup table for converting nibbles to lowercase hex (0-9, a-f)
const HEX_CHARS_LOWER: &[u8; 16] = b"0123456789abcdef";

/// Encode bytes as uppercase hexadecimal string
///
/// This function automatically selects the best available SIMD implementation
/// at runtime based on CPU features.
///
/// # Examples
///
/// ```
/// use litchi_simd::fmt::hex_encode;
///
/// let data = b"\xDE\xAD\xBE\xEF";
/// assert_eq!(hex_encode(data), "DEADBEEF");
/// ```
#[inline]
#[must_use]
pub fn hex_encode(bytes: &[u8]) -> String {
    let mut result = String::with_capacity(bytes.len() * 2);
    hex_encode_to_string(bytes, &mut result, false);
    result
}

/// Encode bytes as lowercase hexadecimal string
///
/// # Examples
///
/// ```
/// use litchi_simd::fmt::hex_encode_lower;
///
/// let data = b"\xDE\xAD\xBE\xEF";
/// assert_eq!(hex_encode_lower(data), "deadbeef");
/// ```
#[inline]
#[must_use]
pub fn hex_encode_lower(bytes: &[u8]) -> String {
    let mut result = String::with_capacity(bytes.len() * 2);
    hex_encode_to_string(bytes, &mut result, true);
    result
}

/// Encode bytes as hexadecimal and append to existing string
///
/// This is more efficient than `hex_encode` when you need to append to an existing string.
///
/// # Arguments
///
/// * `bytes` - Input bytes to encode
/// * `output` - String to append hex output to
/// * `lowercase` - Use lowercase hex characters (a-f) instead of uppercase (A-F)
#[inline]
pub fn hex_encode_to_string(bytes: &[u8], output: &mut String, lowercase: bool) {
    // Reserve exact capacity needed
    output.reserve(bytes.len() * 2);

    #[cfg(all(target_arch = "x86_64", not(miri)))]
    if bytes.len() >= 8 {
        return x86::encode(bytes, output, lowercase);
    }

    #[cfg(all(
        not(miri),
        any(
            all(target_arch = "aarch64", target_feature = "neon"),
            all(target_arch = "wasm32", target_feature = "simd128")
        )
    ))]
    let bytes = {
        let (blocks, tail) = bytes.as_chunks::<16>();
        for block in blocks {
            lanes::append(block, lowercase, output);
        }
        tail
    };
    encode_portable(bytes, output, lowercase);
}

#[inline]
fn encode_portable(bytes: &[u8], output: &mut String, lowercase: bool) {
    let table = if lowercase {
        HEX_CHARS_LOWER
    } else {
        HEX_CHARS
    };
    for &b in bytes {
        output.push(char::from(table[usize::from(b >> 4)]));
        output.push(char::from(table[usize::from(b & 15)]));
    }
}

#[cfg(all(target_arch = "x86_64", not(miri)))]
#[allow(unsafe_code)]
pub(crate) mod x86;

#[cfg(all(
    not(miri),
    any(
        all(target_arch = "aarch64", target_feature = "neon"),
        all(target_arch = "wasm32", target_feature = "simd128")
    )
))]
#[allow(unsafe_code)]
mod lanes;

/// Format uppercase hexadecimal bytes with a separator between adjacent bytes.
#[must_use]
pub fn format_hex_with_separator(bytes: &[u8], separator: &str) -> String {
    let Some((&first, rest)) = bytes.split_first() else {
        return String::new();
    };
    if separator.is_empty() {
        return hex_encode(bytes);
    }
    let pair = |b: u8| {
        [
            HEX_CHARS[usize::from(b >> 4)],
            HEX_CHARS[usize::from(b & 15)],
        ]
    };
    let mut result = Vec::with_capacity(bytes.len() * 2 + rest.len() * separator.len());
    result.extend_from_slice(&pair(first));
    if let &[delimiter] = separator.as_bytes() {
        result.resize(2 + rest.len() * 3, 0);
        for (chunk, &byte) in result[2..].as_chunks_mut::<3>().0.iter_mut().zip(rest) {
            let [hi, lo] = pair(byte);
            *chunk = [delimiter, hi, lo];
        }
    } else {
        for &byte in rest {
            result.extend_from_slice(separator.as_bytes());
            result.extend_from_slice(&pair(byte));
        }
    }
    String::from_utf8(result).expect("ASCII hexadecimal digits and a UTF-8 separator")
}

/// Index of the first invalid ASCII byte in a sequence of hexadecimal pairs.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct InvalidHex(pub usize);

/// Decode complete hexadecimal pairs. Both letter cases are accepted.
///
/// # Errors
///
/// Returns the offset of the first invalid byte, counting from zero.
pub fn decode_pairs(pairs: &[[u8; 2]]) -> Result<Vec<u8>, InvalidHex> {
    let mut result = alloc::vec![0; pairs.len()];
    for (index, (input, out)) in pairs.chunks(32).zip(result.chunks_mut(32)).enumerate() {
        // A full block has no data-dependent branches. Locate errors in source
        // order only when the block contains an invalid digit.
        let mut invalid = false;
        for (&pair, byte) in input.iter().zip(out) {
            let (value, valid) = decode_pair(pair);
            *byte = value;
            invalid |= !valid;
        }
        if invalid {
            for (offset, byte) in input.as_flattened().iter().enumerate() {
                if !byte.is_ascii_hexdigit() {
                    return Err(InvalidHex(index * 64 + offset));
                }
            }
        }
    }
    Ok(result)
}

// Pack each pair independently. Multiplying two packed high nibbles
// by 0x1010 in a 16-bit lane adds the first digit into the second byte.
#[inline]
fn decode_pair([hi, lo]: [u8; 2]) -> (u8, bool) {
    let valid = hi.is_ascii_hexdigit() & lo.is_ascii_hexdigit();
    ((nibble(hi) << 4) | nibble(lo), valid)
}

// For ASCII hex, bit 6 distinguishes letters from digits. Both letter
// cases have low nibbles 1..=6 and need the same offset.
#[inline]
fn nibble(byte: u8) -> u8 {
    (byte & 15) + ((byte >> 6) & 1) * 9
}

#[cfg(test)]
mod tests {
    #![allow(
        clippy::unwrap_used,
        clippy::expect_used,
        reason = "test assertions panic by design"
    )]

    use super::*;
    use alloc::vec;

    fn hex_encode_scalar(bytes: &[u8], output: &mut String, lowercase: bool) {
        use core::fmt::Write;
        for byte in bytes {
            if lowercase {
                write!(output, "{byte:02x}").unwrap();
            } else {
                write!(output, "{byte:02X}").unwrap();
            }
        }
    }

    #[test]
    fn test_hex_encode_basic() {
        let data = b"\x00\x01\x02\x0F\x10\xAB\xCD\xEF\xFF";
        let hex = hex_encode(data);
        assert_eq!(hex, "0001020F10ABCDEFFF");
    }

    #[test]
    fn test_hex_encode_lower() {
        let data = b"\xDE\xAD\xBE\xEF";
        let hex = hex_encode_lower(data);
        assert_eq!(hex, "deadbeef");
    }

    #[test]
    fn test_hex_encode_empty() {
        let data = b"";
        let hex = hex_encode(data);
        assert_eq!(hex, "");
    }

    #[test]
    fn test_format_hex_with_separator() {
        let data = b"\x01\x23\x45\x67";
        assert_eq!(format_hex_with_separator(data, ":"), "01:23:45:67");
        assert_eq!(format_hex_with_separator(data, " "), "01 23 45 67");
        assert_eq!(format_hex_with_separator(data, ""), "01234567");
    }

    #[test]
    fn test_scalar_vs_simd() {
        let data: Vec<u8> = (0..=255).collect();

        let mut scalar_result = String::new();
        hex_encode_scalar(&data, &mut scalar_result, false);

        let simd_result = hex_encode(&data);

        // Both should produce the same result
        assert_eq!(scalar_result, simd_result);
    }

    /// Test all SIMD variants with different data sizes
    /// This ensures each implementation path is tested
    #[test]
    fn test_simd_variants_comprehensive() {
        // Test data of various sizes to trigger different code paths
        let test_cases = vec![
            vec![],                                                      // Empty
            vec![0x42],                                                  // 1 byte (scalar fallback)
            vec![0x01, 0x23, 0x45, 0x67],                                // 4 bytes
            (0..8).collect::<Vec<u8>>(),  // 8 bytes (SSE/SSSE3 boundary)
            (0..16).collect::<Vec<u8>>(), // 16 bytes (AVX2 boundary)
            (0..32).collect::<Vec<u8>>(), // 32 bytes (AVX512 boundary)
            (0..=255).collect::<Vec<u8>>(), // Full byte range
            (0..1000).map(|i| u8::try_from(i % 256).unwrap()).collect(), // Large data
        ];

        for data in test_cases {
            // Generate expected result using scalar implementation
            let mut expected = String::new();
            hex_encode_scalar(&data, &mut expected, false);

            let mut expected_lower = String::new();
            hex_encode_scalar(&data, &mut expected_lower, true);

            // Test uppercase
            let result = hex_encode(&data);
            assert_eq!(
                result,
                expected,
                "Uppercase encoding failed for {} bytes",
                data.len()
            );

            // Test lowercase
            let result_lower = hex_encode_lower(&data);
            assert_eq!(
                result_lower,
                expected_lower,
                "Lowercase encoding failed for {} bytes",
                data.len()
            );
        }
    }

    /// Test with edge cases and special patterns
    #[test]
    fn test_edge_cases() {
        // All zeros
        let zeros = vec![0u8; 100];
        let result = hex_encode(&zeros);
        assert_eq!(result.len(), 200);
        assert!(result.chars().all(|c| c == '0'));

        // All ones (0xFF)
        let ones = vec![0xFFu8; 100];
        let result_ones = hex_encode(&ones);
        assert_eq!(result_ones.len(), 200);
        assert!(result_ones.chars().all(|c| c == 'F'));

        // Alternating pattern
        let alternating: Vec<u8> = (0..128)
            .map(|i| if i % 2 == 0 { 0xAA } else { 0x55 })
            .collect();
        let result_alt = hex_encode(&alternating);
        assert_eq!(result_alt.len(), 256);

        // Test boundary values
        let boundary = vec![0x00, 0x0F, 0x10, 0x7F, 0x80, 0xF0, 0xFF];
        let result_boundary = hex_encode(&boundary);
        assert_eq!(result_boundary, "000F107F80F0FF");
    }

    /// Test lowercase vs uppercase consistency
    #[test]
    fn test_case_consistency() {
        let data: Vec<u8> = (0..=255).collect();

        let upper = hex_encode(&data);
        let lower = hex_encode_lower(&data);

        // Same length
        assert_eq!(upper.len(), lower.len());

        // Only differ in case for hex letters (A-F vs a-f)
        for (u, l) in upper.chars().zip(lower.chars()) {
            if u.is_ascii_digit() {
                assert_eq!(u, l, "Digits should be the same");
            } else {
                assert_eq!(
                    u.to_ascii_lowercase(),
                    l,
                    "Letters should differ only in case"
                );
            }
        }
    }

    /// Benchmark-style test with varying sizes
    #[test]
    fn test_various_sizes() {
        for size in [
            1, 7, 8, 9, 15, 16, 17, 31, 32, 33, 63, 64, 65, 127, 128, 129, 255, 256, 257, 1000,
        ] {
            let data: Vec<u8> = (0..size).map(|i| u8::try_from(i % 256).unwrap()).collect();

            let mut expected = String::new();
            hex_encode_scalar(&data, &mut expected, false);

            let result = hex_encode(&data);
            assert_eq!(
                result, expected,
                "Size {size} failed: expected {expected}, got {result}"
            );
        }
    }
}
