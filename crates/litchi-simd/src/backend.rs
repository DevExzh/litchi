//! Portable implementation used when no vector backend is compiled.

#[inline]
pub(crate) fn mask(block: &[u8; 64]) -> u64 {
    block.iter().enumerate().fold(0, |bits, (i, &b)| {
        bits | (u64::from(matches!(b, b'&' | b'<' | b'>' | b'"' | b'\'')) << i)
    })
}
