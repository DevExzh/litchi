//! Byte shuffles for hex output. All writes here append ASCII table entries.
use super::{HEX_CHARS, HEX_CHARS_LOWER, String};
use core::arch::x86_64::*;
use std::{is_x86_feature_detected, sync::OnceLock};

type Encoder = unsafe fn(&[u8], &mut String, bool);

pub(super) fn encode(bytes: &[u8], output: &mut String, lowercase: bool) {
    static ENCODE: OnceLock<Encoder> = OnceLock::new();
    let encode = ENCODE.get_or_init(|| {
        if is_x86_feature_detected!("avx512bw") && is_x86_feature_detected!("avx512vl") {
            hex_encode_avx512
        } else if is_x86_feature_detected!("avx2") {
            hex_encode_avx2
        } else if is_x86_feature_detected!("ssse3") {
            hex_encode_ssse3
        } else {
            super::encode_portable
        }
    });
    // SAFETY: selection checks every required target feature before caching.
    unsafe { encode(bytes, output, lowercase) }
}

#[target_feature(enable = "ssse3")]
unsafe fn hex_encode_ssse3(bytes: &[u8], output: &mut String, lowercase: bool) {
    let hex_table_vec = if lowercase {
        // SAFETY: the hex table is a 16-byte static array; `loadu` does not require alignment.
        unsafe { _mm_loadu_si128(HEX_CHARS_LOWER.as_ptr().cast()) }
    } else {
        // SAFETY: same as above.
        unsafe { _mm_loadu_si128(HEX_CHARS.as_ptr().cast()) }
    };

    // SAFETY: only valid ASCII hex characters are appended, keeping the `String` valid UTF-8.
    let buf = unsafe { output.as_mut_vec() };
    let mut i = 0;

    let mask_0f = _mm_set1_epi8(0x0F);

    // Process 8 bytes at a time (produces 16 hex chars)
    while i + 8 <= bytes.len() {
        // Load 8 bytes into lower 64 bits
        // SAFETY: `i + 8 <= bytes.len()`, so 8 bytes are readable at `bytes[i..]`;
        // `loadl` does not require alignment.
        let input = unsafe { _mm_loadl_epi64(bytes[i..].as_ptr().cast()) };

        // Extract high and low nibbles
        let high = _mm_and_si128(_mm_srli_epi16(input, 4), mask_0f);
        let low = _mm_and_si128(input, mask_0f);

        // Interleave high and low nibbles: [h0, l0, h1, l1, h2, l2, h3, l3, ...]
        // unpacklo operates on the lower 64 bits (8 bytes) which is what we need
        let nibbles = _mm_unpacklo_epi8(high, low);

        // Use PSHUFB to lookup hex characters
        let hex_chars = _mm_shuffle_epi8(hex_table_vec, nibbles);

        // Store result (16 bytes = 16 hex chars)
        let mut result: [u8; 16] = [0; 16];
        // SAFETY: `result` is a 16-byte local; `storeu` does not require alignment.
        unsafe { _mm_storeu_si128(result.as_mut_ptr().cast(), hex_chars) };

        buf.extend_from_slice(&result);
        i += 8;
    }

    // Handle remaining bytes with scalar code
    let hex_table = if lowercase {
        HEX_CHARS_LOWER
    } else {
        HEX_CHARS
    };

    for &byte in &bytes[i..] {
        let high = (byte >> 4) as usize;
        let low = (byte & 0x0F) as usize;
        buf.push(hex_table[high]);
        buf.push(hex_table[low]);
    }
}

#[target_feature(enable = "avx2")]
unsafe fn hex_encode_avx2(bytes: &[u8], output: &mut String, lowercase: bool) {
    // SAFETY: the table and the tail encoder append only ASCII digits.
    let buf = unsafe { output.as_mut_vec() };
    let mut i = 0;

    // Process 16 bytes at a time (produces 32 hex chars)
    while i + 16 <= bytes.len() {
        // SAFETY: `i + 16 <= bytes.len()`, so 16 bytes are readable at `bytes[i..]`;
        // `loadu` does not require alignment.
        let input = unsafe { _mm_loadu_si128(bytes[i..].as_ptr().cast()) };

        // Extract high and low nibbles
        let high_128 = _mm_and_si128(_mm_srli_epi16(input, 4), _mm_set1_epi8(0x0F));
        let low_128 = _mm_and_si128(input, _mm_set1_epi8(0x0F));

        // Interleave nibbles in the low 64 bits (first 8 bytes)
        let nibbles_lo = _mm_unpacklo_epi8(high_128, low_128);
        // Interleave nibbles in the high 64 bits (second 8 bytes)
        let nibbles_hi = _mm_unpackhi_epi8(high_128, low_128);

        // Load hex table and lookup
        // SAFETY: the hex tables are 16-byte static arrays; `loadu` is unaligned-safe.
        let hex_table_128 = unsafe {
            _mm_loadu_si128(
                if lowercase {
                    HEX_CHARS_LOWER
                } else {
                    HEX_CHARS
                }
                .as_ptr()
                .cast(),
            )
        };
        let hex_lo = _mm_shuffle_epi8(hex_table_128, nibbles_lo);
        let hex_hi = _mm_shuffle_epi8(hex_table_128, nibbles_hi);

        // Store results (16 + 16 = 32 hex chars)
        let mut result: [u8; 32] = [0; 32];
        // SAFETY: `result` is a 32-byte local; `storeu` does not require alignment.
        unsafe { _mm_storeu_si128(result.as_mut_ptr().cast(), hex_lo) };
        // SAFETY: the second 16-byte half of `result` is fully writable.
        unsafe { _mm_storeu_si128(result[16..].as_mut_ptr().cast(), hex_hi) };

        buf.extend_from_slice(&result);
        i += 16;
    }

    // Handle remaining bytes with SSSE3
    if i < bytes.len() {
        // SAFETY: AVX2 implies SSSE3 support.
        unsafe { hex_encode_ssse3(&bytes[i..], output, lowercase) };
    }
}

#[target_feature(enable = "avx512f,avx512bw,avx512vl")]
unsafe fn hex_encode_avx512(bytes: &[u8], output: &mut String, lowercase: bool) {
    // SAFETY: the table and the tail encoder append only ASCII digits.
    let buf = unsafe { output.as_mut_vec() };
    let mut i = 0;

    // Process 32 bytes at a time (produces 64 hex chars)
    while i + 32 <= bytes.len() {
        // SAFETY: `i + 32 <= bytes.len()`, so 32 bytes are readable at `bytes[i..]`;
        // `loadu` does not require alignment.
        let input = unsafe { _mm256_loadu_si256(bytes[i..].as_ptr().cast()) };

        // Split into two 128-bit lanes
        let input_lo = _mm256_castsi256_si128(input);
        let input_hi = _mm256_extracti128_si256(input, 1);

        // Process each 128-bit lane
        // SAFETY: the hex tables are 16-byte static arrays; `loadu` is unaligned-safe.
        let hex_table_128 = unsafe {
            _mm_loadu_si128(
                if lowercase {
                    HEX_CHARS_LOWER
                } else {
                    HEX_CHARS
                }
                .as_ptr()
                .cast(),
            )
        };
        let mask_0f = _mm_set1_epi8(0x0F);

        // First 16 bytes
        let high_lo = _mm_and_si128(_mm_srli_epi16(input_lo, 4), mask_0f);
        let low_lo = _mm_and_si128(input_lo, mask_0f);
        let nibbles_lo_lo = _mm_unpacklo_epi8(high_lo, low_lo);
        let nibbles_lo_hi = _mm_unpackhi_epi8(high_lo, low_lo);
        let hex_lo_lo = _mm_shuffle_epi8(hex_table_128, nibbles_lo_lo);
        let hex_lo_hi = _mm_shuffle_epi8(hex_table_128, nibbles_lo_hi);

        // Second 16 bytes
        let high_hi = _mm_and_si128(_mm_srli_epi16(input_hi, 4), mask_0f);
        let low_hi = _mm_and_si128(input_hi, mask_0f);
        let nibbles_hi_lo = _mm_unpacklo_epi8(high_hi, low_hi);
        let nibbles_hi_hi = _mm_unpackhi_epi8(high_hi, low_hi);
        let hex_hi_lo = _mm_shuffle_epi8(hex_table_128, nibbles_hi_lo);
        let hex_hi_hi = _mm_shuffle_epi8(hex_table_128, nibbles_hi_hi);

        // Store results (64 hex chars total)
        let mut result: [u8; 64] = [0; 64];
        // SAFETY: `result` is a 64-byte local; `storeu` does not require alignment.
        unsafe { _mm_storeu_si128(result.as_mut_ptr().cast(), hex_lo_lo) };
        // SAFETY: bytes 16..32 of `result` are fully writable.
        unsafe { _mm_storeu_si128(result[16..].as_mut_ptr().cast(), hex_lo_hi) };
        // SAFETY: bytes 32..48 of `result` are fully writable.
        unsafe { _mm_storeu_si128(result[32..].as_mut_ptr().cast(), hex_hi_lo) };
        // SAFETY: bytes 48..64 of `result` are fully writable.
        unsafe { _mm_storeu_si128(result[48..].as_mut_ptr().cast(), hex_hi_hi) };

        buf.extend_from_slice(&result);
        i += 32;
    }

    // Handle remaining bytes with AVX2
    if i < bytes.len() {
        // SAFETY: all CPUs with AVX-512F/BW/VL support AVX2.
        unsafe { hex_encode_avx2(&bytes[i..], output, lowercase) };
    }
}

#[cfg(test)]
pub(crate) fn check_encoders(bytes: &[u8], lowercase: bool, expected: &str) {
    let encoders: [(Encoder, bool); 4] = [
        (super::encode_portable, true),
        (hex_encode_ssse3, is_x86_feature_detected!("ssse3")),
        (hex_encode_avx2, is_x86_feature_detected!("avx2")),
        (
            hex_encode_avx512,
            is_x86_feature_detected!("avx512bw") && is_x86_feature_detected!("avx512vl"),
        ),
    ];
    for (encode, enabled) in encoders {
        if enabled {
            let mut output = String::new();
            // SAFETY: enabled checks the required features of this encoder.
            unsafe { encode(bytes, &mut output, lowercase) }
            assert_eq!(output, expected);
        }
    }
}
