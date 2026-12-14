//! Runtime selection is independent of the input and cached across scans.

use super::NEEDLES;
use core::arch::x86_64::*;
use std::{is_x86_feature_detected, sync::OnceLock};

type Mask = unsafe fn(&[u8; 64]) -> u64;

#[inline]
pub(super) fn mask(block: &[u8; 64]) -> u64 {
    static SELECTED: OnceLock<Mask> = OnceLock::new();
    let selected = SELECTED.get_or_init(|| {
        if is_x86_feature_detected!("avx512bw") {
            avx512
        } else if is_x86_feature_detected!("avx2") {
            avx2
        } else if is_x86_feature_detected!("ssse3") {
            shuffle
        } else {
            sse2
        }
    });
    // SAFETY: the only initializer checks each backend's target features.
    // SSE2 is part of the x86-64 baseline.
    unsafe { selected(block) }
}

#[target_feature(enable = "sse2")]
fn sse2(block: &[u8; 64]) -> u64 {
    let mut mask = 0;
    for (index, lane) in block.as_chunks::<16>().0.iter().enumerate() {
        // SAFETY: the complete 16-byte lane is readable, alignment is immaterial.
        let v = unsafe { _mm_loadu_si128(lane.as_ptr().cast()) };
        let mut hits = _mm_setzero_si128();
        for byte in [b'"', b'&', b'\'', b'<', b'>'] {
            hits = _mm_or_si128(hits, _mm_cmpeq_epi8(v, _mm_set1_epi8(byte as i8)));
        }
        mask |= (_mm_movemask_epi8(hits) as u64) << (16 * index);
    }
    mask
}

// PSHUFB selects by the low nibble. A set high bit produces zero, which
// cannot compare equal to a byte with its high bit set.
#[target_feature(enable = "ssse3")]
fn shuffle(block: &[u8; 64]) -> u64 {
    // SAFETY: the constant table contains exactly 16 readable bytes.
    let table = unsafe { _mm_loadu_si128(NEEDLES.as_ptr().cast()) };
    let mut mask = 0;
    for (index, lane) in block.as_chunks::<16>().0.iter().enumerate() {
        // SAFETY: each chunk contains exactly 16 bytes and the load is unaligned.
        let v = unsafe { _mm_loadu_si128(lane.as_ptr().cast()) };
        let hits = _mm_cmpeq_epi8(v, _mm_shuffle_epi8(table, v));
        mask |= (_mm_movemask_epi8(hits) as u64) << (16 * index);
    }
    mask
}

#[target_feature(enable = "avx2")]
fn avx2(block: &[u8; 64]) -> u64 {
    // SAFETY: the constant table contains exactly 16 readable bytes.
    let table = _mm256_broadcastsi128_si256(unsafe { _mm_loadu_si128(NEEDLES.as_ptr().cast()) });
    let mut mask = 0;
    for (index, lane) in block.as_chunks::<32>().0.iter().enumerate() {
        // SAFETY: each chunk contains exactly 32 bytes and the load is unaligned.
        let v = unsafe { _mm256_loadu_si256(lane.as_ptr().cast()) };
        let hits = _mm256_cmpeq_epi8(v, _mm256_shuffle_epi8(table, v));
        mask |= u64::from(_mm256_movemask_epi8(hits) as u32) << (32 * index);
    }
    mask
}

#[target_feature(enable = "avx512bw")]
fn avx512(block: &[u8; 64]) -> u64 {
    // SAFETY: both unaligned loads cover precisely their input arrays.
    let (table, v) = unsafe {
        (
            _mm_loadu_si128(NEEDLES.as_ptr().cast()),
            _mm512_loadu_si512(block.as_ptr().cast()),
        )
    };
    _mm512_cmpeq_epi8_mask(v, _mm512_shuffle_epi8(_mm512_broadcast_i32x4(table), v))
}

#[cfg(test)]
pub(super) fn forced_masks() -> impl Iterator<Item = (&'static str, impl Fn(&[u8; 64]) -> u64)> {
    let choices: [(&str, Mask, bool); 4] = [
        ("sse2", sse2, true),
        ("ssse3", shuffle, is_x86_feature_detected!("ssse3")),
        ("avx2", avx2, is_x86_feature_detected!("avx2")),
        ("avx512bw", avx512, is_x86_feature_detected!("avx512bw")),
    ];
    choices
        .into_iter()
        .filter(|entry| entry.2)
        .map(|(name, mask, _)| {
            // SAFETY: the filter excludes unsupported target features.
            (name, move |block: &[u8; 64]| unsafe { mask(block) })
        })
}
