//! Bounded attribute iteration for readers that stop at the first error.
//!
//! [`BytesStartExt::checked_attributes`] preserves quick-xml's first error and
//! its byte positions. It checks short tags inline and switches to an ordered
//! map after 32 names to bound the cost on hostile tags.
//!
//! Readers that skip errors and continue use
//! `litchi_ooxml_common::xml::attributes::first_wins`. Readers that need no
//! duplicate check can use [`BytesStartExt::unchecked_attributes`].

#[doc(hidden)]
pub mod start_tag;

pub use xml_minifier::xml_attributes::{BytesStartExt, CheckedAttributes};

#[doc(hidden)]
pub use xml_minifier::xml_attributes::{SeenNames, SeenNames as SharedSeenNames};

/// Parse an unsigned decimal attribute or relationship ID suffix without a sign.
#[doc(hidden)]
#[inline]
pub fn parse_decimal_u32(input: &[u8]) -> Option<u32> {
    // Builds with these CPU features accept at most 16 bytes, including
    // leading zeros. Other builds accept any number of leading zeros.
    let single_block = cfg!(any(
        all(target_arch = "aarch64", target_feature = "neon"),
        all(
            target_feature = "sse2",
            target_feature = "sse3",
            target_feature = "sse4.1",
            target_feature = "ssse3"
        )
    ));
    let (&first, rest) = input.split_first()?;
    if !first.is_ascii_digit() || (single_block && input.len() > 16) {
        return None;
    }
    let mut n = u32::from(first - b'0');
    for &byte in rest {
        if !byte.is_ascii_digit() {
            return None;
        }
        n = n.checked_mul(10)?.checked_add(u32::from(byte - b'0'))?;
    }
    Some(n)
}

#[cfg(test)]
mod tests {
    use super::parse_decimal_u32;

    #[test]
    fn unsigned_decimal_boundaries() {
        for invalid in [
            b"".as_slice(),
            b"+",
            b"+1",
            b"-0",
            b" 1",
            b"1 ",
            b"\xff",
            b"4294967296",
        ] {
            assert_eq!(parse_decimal_u32(invalid), None, "{invalid:?}");
        }
        assert_eq!(parse_decimal_u32(b"0"), Some(0));
        assert_eq!(parse_decimal_u32(b"0000004294967295"), Some(u32::MAX));
        let long = parse_decimal_u32(b"00000004294967295");
        if cfg!(any(
            target_feature = "sse4.1",
            all(target_arch = "aarch64", target_feature = "neon")
        )) {
            assert_eq!(long, None);
        } else {
            assert_eq!(long, Some(u32::MAX));
        }
    }
}
