//! Portable byte comparison, XML scanning, hexadecimal conversion and XOR.
//!
//! The slice interfaces are safe on every supported architecture. Existing
//! register-level comparisons retain their CPU feature preconditions.
#![no_std]
#![deny(unsafe_code, missing_docs)]

extern crate alloc;

pub mod cmp;
pub mod fmt;
pub mod xor;

#[cfg(any(test, target_arch = "x86_64"))]
extern crate std;

#[cfg_attr(all(target_arch = "x86_64", not(miri)), path = "x86.rs")]
#[cfg_attr(
    all(target_arch = "aarch64", target_feature = "neon", not(miri)),
    path = "neon.rs"
)]
#[cfg_attr(
    all(target_arch = "wasm32", target_feature = "simd128", not(miri)),
    path = "wasm.rs"
)]
#[allow(unsafe_code)]
mod backend;

// Each special byte has a distinct low nibble. Compare the input against the
// selected byte, using a nonzero sentinel at index zero so NUL cannot match.
// All other empty slots hold zero, whose low nibble cannot select them.
const NEEDLES: [u8; 16] = [
    1, 0, b'"', 0, 0, 0, b'&', b'\'', 0, 0, 0, 0, b'<', 0, b'>', 0,
];

#[inline]
fn special(byte: u8) -> bool {
    NEEDLES[usize::from(byte & 15)] == byte
}

/// Yields byte offsets of the five XML escape characters in ascending order.
///
/// Offsets in a UTF-8 input are always character boundaries. Only whole
/// 64-byte blocks are passed to the platform implementation.
#[inline]
pub fn xml_escape_positions(bytes: &[u8]) -> impl Iterator<Item = usize> + '_ {
    positions_with(bytes, backend::mask)
}

#[inline]
fn positions_with(bytes: &[u8], mask: impl Fn(&[u8; 64]) -> u64) -> impl Iterator<Item = usize> {
    let (blocks, tail) = bytes.as_chunks::<64>();
    let full = blocks.iter().enumerate().flat_map(move |(index, block)| {
        let mut bits = mask(block);
        core::iter::from_fn(move || {
            if bits == 0 {
                return None;
            }
            let lane = bits.trailing_zeros() as usize;
            bits &= bits - 1;
            Some(index * 64 + lane)
        })
    });
    let start = bytes.len() - tail.len();
    full.chain(
        tail.iter()
            .enumerate()
            .filter_map(move |(index, &byte)| special(byte).then_some(start + index)),
    )
}

#[cfg(test)]
mod tests;
