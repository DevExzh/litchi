//! Byte comparison, hexadecimal formatting and XOR.
//!
//! The original public paths remain available here for compatibility.

pub use litchi_simd::{cmp, xor};

/// Hexadecimal formatting helpers.
pub mod fmt {
    pub use litchi_simd::fmt::{
        format_hex_with_separator, hex_encode, hex_encode_lower, hex_encode_to_string,
    };
}
