use super::NEEDLES;
use core::arch::wasm32::*;

#[inline]
pub(super) fn mask(block: &[u8; 64]) -> u64 {
    // SAFETY: simd128 is enabled for this module and the table is 16 bytes.
    let table = unsafe { v128_load(NEEDLES.as_ptr().cast()) };
    let mut mask = 0;
    for (index, lane) in block.as_chunks::<16>().0.iter().enumerate() {
        // SAFETY: each chunk contains exactly 16 bytes, with no alignment requirement.
        let v = unsafe { v128_load(lane.as_ptr().cast()) };
        let expected = i8x16_swizzle(table, v128_and(v, u8x16_splat(15)));
        mask |= u64::from(u8x16_bitmask(u8x16_eq(v, expected))) << (16 * index);
    }
    mask
}
