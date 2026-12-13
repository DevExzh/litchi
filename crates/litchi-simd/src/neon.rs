use super::NEEDLES;
use core::arch::aarch64::*;

#[inline]
pub(super) fn mask(block: &[u8; 64]) -> u64 {
    // SAFETY: this module is only built for targets with NEON enabled.
    unsafe { neon_mask(block) }
}

#[target_feature(enable = "neon")]
fn neon_mask(block: &[u8; 64]) -> u64 {
    const WEIGHTS: [u8; 16] = [1, 2, 4, 8, 16, 32, 64, 128, 1, 2, 4, 8, 16, 32, 64, 128];
    // SAFETY: NEON is enabled for this module and both arrays contain 16 bytes.
    let (table, weights) = unsafe { (vld1q_u8(NEEDLES.as_ptr()), vld1q_u8(WEIGHTS.as_ptr())) };
    let mut mask = 0;
    for (index, lane) in block.as_chunks::<16>().0.iter().enumerate() {
        // SAFETY: the load is unaligned and the whole 16-byte lane is readable.
        let v = unsafe { vld1q_u8(lane.as_ptr()) };
        let expected = vqtbl1q_u8(table, vandq_u8(v, vdupq_n_u8(15)));
        let hits = vandq_u8(vceqq_u8(expected, v), weights);
        let lo = vaddv_u8(vget_low_u8(hits));
        let hi = vaddv_u8(vget_high_u8(hits));
        mask |= u64::from(u16::from_le_bytes([lo, hi])) << (16 * index);
    }
    mask
}
