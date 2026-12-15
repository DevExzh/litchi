//! Byte masks and comparisons.

#[cfg(any(target_arch = "x86_64", target_arch = "aarch64"))]
#[allow(unsafe_code)]
mod registers;
#[cfg(any(target_arch = "x86_64", target_arch = "aarch64"))]
pub use registers::*;

/// Result of a SIMD comparison operation
///
/// The mask is represented as a vector where each element is either all 1s (true)
/// or all 0s (false).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SimdMask {
    /// The underlying mask bits
    pub mask: u64,
}

impl SimdMask {
    /// Create a new SIMD mask from raw bits
    #[inline]
    #[must_use]
    pub const fn new(mask: u64) -> Self {
        Self { mask }
    }

    /// Check if all bits are set
    #[inline]
    #[must_use]
    pub const fn all(self) -> bool {
        self.mask == u64::MAX
    }

    /// Check if any bit is set
    #[inline]
    #[must_use]
    pub const fn any(self) -> bool {
        self.mask != 0
    }

    /// Check if no bits are set
    #[inline]
    #[must_use]
    pub const fn none(self) -> bool {
        self.mask == 0
    }
}

// ============================================================================
// High-level API - Runtime feature detection
// ============================================================================

/// Compare two slices of u8 for equality
///
/// This function automatically selects the best available SIMD implementation
/// based on runtime CPU feature detection.
///
/// # Examples
///
/// ```rust
/// use litchi_simd::cmp::simd_eq_u8;
///
/// let a = vec![1u8, 2, 3, 4];
/// let b = vec![1u8, 2, 0, 4];
/// let mut result = vec![0u8; 4];
///
/// simd_eq_u8(&a, &b, &mut result);
/// // result contains: [255, 255, 0, 255]
/// ```
///
/// # Panics
///
/// Panics if `a`, `b`, and `result` do not all have the same length.
pub fn simd_eq_u8(a: &[u8], b: &[u8], result: &mut [u8]) {
    assert_eq!(a.len(), b.len());
    assert_eq!(a.len(), result.len());

    compare::<false>(a, b, result);
}

/// Write 0xff for unequal bytes and zero for equal bytes.
///
/// # Panics
///
/// Panics if the slice lengths differ.
pub fn simd_ne_u8(a: &[u8], b: &[u8], result: &mut [u8]) {
    assert_eq!(a.len(), b.len());
    assert_eq!(a.len(), result.len());
    compare::<true>(a, b, result);
}

#[inline]
fn compare<const INVERT: bool>(a: &[u8], b: &[u8], result: &mut [u8]) {
    #[cfg(all(target_arch = "x86_64", not(miri)))]
    if a.len() >= 32 {
        return vector::compare::<INVERT>(a, b, result);
    }
    compare_bytes::<INVERT>(a, b, result);
}

// The mask is produced in one pass, including for inequality. Fixed-width
// loads and stores are selected by LLVM for the enabled target features.
#[inline(always)]
fn compare_bytes<const INVERT: bool>(a: &[u8], b: &[u8], result: &mut [u8]) {
    for ((&left, &right), out) in a.iter().zip(b).zip(result) {
        *out = 0u8.wrapping_sub(u8::from((left == right) ^ INVERT));
    }
}

#[cfg(all(target_arch = "x86_64", not(miri)))]
#[allow(unsafe_code)]
mod vector {
    #[inline]
    pub(super) fn compare<const INVERT: bool>(a: &[u8], b: &[u8], result: &mut [u8]) {
        if std::is_x86_feature_detected!("avx2") {
            // SAFETY: AVX2 support was checked above.
            unsafe { avx2::<INVERT>(a, b, result) }
        } else {
            super::compare_bytes::<INVERT>(a, b, result);
        }
    }

    pub(super) fn all_zero(bytes: &[u8]) -> bool {
        if std::is_x86_feature_detected!("avx2") {
            // SAFETY: the CPU supports AVX2.
            unsafe { zero_avx2(bytes) }
        } else {
            super::zero_portable(bytes)
        }
    }

    #[target_feature(enable = "avx2")]
    fn zero_avx2(bytes: &[u8]) -> bool {
        use core::arch::x86_64::*;
        let (blocks, tail) = bytes.as_chunks::<128>();
        for block in blocks {
            let lanes = block.as_chunks::<32>().0;
            // SAFETY: all four 32-byte loads are contained in the current
            // block and do not require alignment.
            let [a, b, c, d] = unsafe {
                [
                    _mm256_loadu_si256(lanes[0].as_ptr().cast()),
                    _mm256_loadu_si256(lanes[1].as_ptr().cast()),
                    _mm256_loadu_si256(lanes[2].as_ptr().cast()),
                    _mm256_loadu_si256(lanes[3].as_ptr().cast()),
                ]
            };
            let any = _mm256_or_si256(_mm256_or_si256(a, b), _mm256_or_si256(c, d));
            if _mm256_testz_si256(any, any) == 0 {
                return false;
            }
        }
        super::zero_portable(tail)
    }

    #[target_feature(enable = "avx2")]
    fn avx2<const INVERT: bool>(a: &[u8], b: &[u8], result: &mut [u8]) {
        super::compare_bytes::<INVERT>(a, b, result);
    }
}

/// True if every byte is zero, including for an empty slice.
#[inline]
#[must_use]
pub fn is_all_zero(bytes: &[u8]) -> bool {
    #[cfg(all(target_arch = "x86_64", not(miri)))]
    if bytes.len() >= 128 {
        return vector::all_zero(bytes);
    }
    zero_portable(bytes)
}

#[inline]
fn zero_portable(bytes: &[u8]) -> bool {
    let (blocks, tail) = bytes.as_chunks::<16>();
    blocks.iter().all(|block| *block == [0; 16]) && tail.iter().all(|&b| b == 0)
}

#[cfg(test)]
fn simd_eq_u8_scalar(a: &[u8], b: &[u8], result: &mut [u8]) {
    for i in 0..a.len() {
        result[i] = if a[i] == b[i] { 255 } else { 0 };
    }
}

#[cfg(test)]
fn is_all_zero_scalar(bytes: &[u8]) -> bool {
    bytes.iter().all(|&byte| byte == 0)
}

#[cfg(test)]
mod tests {
    #![allow(
        clippy::unwrap_used,
        clippy::expect_used,
        reason = "test assertions panic by design"
    )]

    use super::*;
    use alloc::{vec, vec::Vec};

    #[test]
    fn test_simd_eq_u8() {
        let a = vec![1u8, 2, 3, 4, 5, 6, 7, 8];
        let b = vec![1u8, 2, 0, 4, 5, 0, 7, 8];
        let mut result = vec![0u8; 8];

        simd_eq_u8(&a, &b, &mut result);

        assert_eq!(result[0], 0xFF);
        assert_eq!(result[1], 0xFF);
        assert_eq!(result[2], 0x00);
        assert_eq!(result[3], 0xFF);
        assert_eq!(result[4], 0xFF);
        assert_eq!(result[5], 0x00);
        assert_eq!(result[6], 0xFF);
        assert_eq!(result[7], 0xFF);
    }

    #[test]
    fn test_simd_ne_u8() {
        let a = vec![1u8, 2, 3, 4];
        let b = vec![1u8, 2, 0, 4];
        let mut result = vec![0u8; 4];

        simd_ne_u8(&a, &b, &mut result);

        assert_eq!(result[0], 0x00);
        assert_eq!(result[1], 0x00);
        assert_eq!(result[2], 0xFF);
        assert_eq!(result[3], 0x00);
    }

    #[test]
    fn test_scalar_fallback() {
        let a = vec![10u8, 20, 30, 40];
        let b = vec![10u8, 25, 30, 45];
        let mut result = vec![0u8; 4];

        simd_eq_u8_scalar(&a, &b, &mut result);

        assert_eq!(result[0], 0xFF);
        assert_eq!(result[1], 0x00);
        assert_eq!(result[2], 0xFF);
        assert_eq!(result[3], 0x00);
    }

    #[test]
    fn test_is_all_zero() {
        // Test all zeros
        let zeros = [0u8; 16];
        assert!(is_all_zero(&zeros));

        // Test with one non-zero byte at different positions
        let mut data = [0u8; 16];
        data[0] = 1;
        assert!(!is_all_zero(&data));

        data[0] = 0;
        data[8] = 1;
        assert!(!is_all_zero(&data));

        data[8] = 0;
        data[15] = 1;
        assert!(!is_all_zero(&data));

        // Test with all non-zero
        let all_ones = [0xFFu8; 16];
        assert!(!is_all_zero(&all_ones));

        // Test different sizes
        assert!(is_all_zero(&[0u8; 8]));
        assert!(is_all_zero(&[0u8; 32]));
        assert!(is_all_zero(&[0u8; 64]));

        assert!(!is_all_zero(&[1u8]));
        assert!(is_all_zero(&[0u8]));

        // Test edge case with size not aligned to SIMD width
        let mut unaligned = vec![0u8; 17];
        assert!(is_all_zero(&unaligned));
        unaligned[16] = 1;
        assert!(!is_all_zero(&unaligned));
    }

    /// Test SIMD operations with various data sizes to trigger different code paths
    #[test]
    fn test_simd_various_sizes() {
        // Test sizes that trigger different SIMD implementations:
        // - Small (< 16): scalar or SSE
        // - Medium (16-31): SSE2/SSSE3
        // - Large (32+): AVX2
        // - Very large (64+): AVX-512
        let test_sizes = vec![1, 7, 8, 15, 16, 17, 31, 32, 33, 63, 64, 65, 127, 128, 256];

        for size in test_sizes {
            // Create test data
            let a: Vec<u8> = (0..size).map(|i| u8::try_from(i % 256).unwrap()).collect();
            let mut b = a.clone();

            // Make some elements different
            if size > 4 {
                b[size / 4] = b[size / 4].wrapping_add(1);
                b[size / 2] = b[size / 2].wrapping_add(1);
                b[size * 3 / 4] = b[size * 3 / 4].wrapping_add(1);
            }

            let mut result = vec![0u8; size];

            // Test equality
            simd_eq_u8(&a, &b, &mut result);
            for i in 0..size {
                if a[i] == b[i] {
                    assert_eq!(result[i], 0xFF, "Size {size}, index {i}: equality mismatch");
                } else {
                    assert_eq!(result[i], 0x00, "Size {size}, index {i}: equality mismatch");
                }
            }

            // Test inequality
            simd_ne_u8(&a, &b, &mut result);
            for i in 0..size {
                if a[i] == b[i] {
                    assert_eq!(
                        result[i], 0x00,
                        "Size {size}, index {i}: inequality mismatch"
                    );
                } else {
                    assert_eq!(
                        result[i], 0xFF,
                        "Size {size}, index {i}: inequality mismatch"
                    );
                }
            }
        }
    }

    /// Test edge cases: empty arrays, single elements
    #[test]
    fn test_simd_edge_cases() {
        // Empty arrays
        let empty_a: Vec<u8> = vec![];
        let empty_b: Vec<u8> = vec![];
        let mut empty_result: Vec<u8> = vec![];
        simd_eq_u8(&empty_a, &empty_b, &mut empty_result);
        assert_eq!(empty_result.len(), 0);

        // Single element - equal
        let a = vec![42u8];
        let b = vec![42u8];
        let mut result = vec![0u8];
        simd_eq_u8(&a, &b, &mut result);
        assert_eq!(result[0], 0xFF);

        // Single element - not equal
        let a_ne = vec![42u8];
        let b_ne = vec![43u8];
        let mut result_ne = vec![0u8];
        simd_eq_u8(&a_ne, &b_ne, &mut result_ne);
        assert_eq!(result_ne[0], 0x00);
    }

    /// Test with all identical elements
    #[test]
    fn test_simd_identical_elements() {
        let sizes = vec![8, 16, 32, 64, 100];

        for size in sizes {
            // All equal
            let a = vec![0x55u8; size];
            let b = vec![0x55u8; size];
            let mut result = vec![0u8; size];

            simd_eq_u8(&a, &b, &mut result);
            for &val in &result {
                assert_eq!(val, 0xFF, "All equal test failed for size {size}");
            }

            // All different
            let a_diff = vec![0x55u8; size];
            let b_diff = vec![0xAAu8; size];
            let mut result_diff = vec![0u8; size];

            simd_eq_u8(&a_diff, &b_diff, &mut result_diff);
            for &val in &result_diff {
                assert_eq!(val, 0x00, "All different test failed for size {size}");
            }
        }
    }

    /// Test boundary values (0x00, 0xFF, etc.)
    #[test]
    fn test_simd_boundary_values() {
        let test_values = vec![
            (0x00u8, 0x00u8, true),
            (0xFFu8, 0xFFu8, true),
            (0x00u8, 0xFFu8, false),
            (0xFFu8, 0x00u8, false),
            (0x80u8, 0x80u8, true),
            (0x7Fu8, 0x80u8, false),
        ];

        for (val_a, val_b, should_equal) in test_values {
            let a = vec![val_a; 64];
            let b = vec![val_b; 64];
            let mut result = vec![0u8; 64];

            simd_eq_u8(&a, &b, &mut result);

            let expected = if should_equal { 0xFF } else { 0x00 };
            for &val in &result {
                assert_eq!(
                    val, expected,
                    "Boundary value test failed: 0x{val_a:02X} vs 0x{val_b:02X}"
                );
            }
        }
    }

    /// Test alternating patterns
    #[test]
    fn test_simd_alternating_patterns() {
        let size = 128;
        let mut a = vec![0u8; size];
        let mut b = vec![0u8; size];

        // Create alternating pattern: equal, not-equal, equal, not-equal, ...
        for i in 0..size {
            a[i] = u8::try_from(i % 2).unwrap();
            b[i] = if i % 4 < 2 {
                u8::try_from(i % 2).unwrap()
            } else {
                u8::try_from((i + 1) % 2).unwrap()
            };
        }

        let mut result = vec![0u8; size];
        simd_eq_u8(&a, &b, &mut result);

        for i in 0..size {
            let expected = if a[i] == b[i] { 0xFF } else { 0x00 };
            assert_eq!(
                result[i], expected,
                "Alternating pattern failed at index {i}"
            );
        }
    }

    /// Test that SIMD and scalar implementations produce the same results
    #[test]
    fn test_simd_vs_scalar_consistency() {
        let test_data = vec![
            (vec![1, 2, 3, 4, 5, 6, 7, 8], vec![1, 2, 3, 4, 5, 6, 7, 8]),
            (vec![0; 64], vec![0; 64]),
            (vec![0xFF; 64], vec![0xFF; 64]),
            (
                (0..100).map(|x| u8::try_from(x).unwrap()).collect(),
                (0..100).map(|x| u8::try_from(x).unwrap()).collect(),
            ),
            (
                (0..100).map(|x| u8::try_from(x).unwrap()).collect(),
                (0..100).map(|x| u8::try_from(x + 1).unwrap()).collect(),
            ),
        ];

        for (a, b) in test_data {
            let mut simd_result = vec![0u8; a.len()];
            let mut scalar_result = vec![0u8; a.len()];

            simd_eq_u8(&a, &b, &mut simd_result);
            simd_eq_u8_scalar(&a, &b, &mut scalar_result);

            assert_eq!(simd_result, scalar_result, "SIMD and scalar results differ");
        }
    }

    /// Test `is_all_zero` with various patterns
    #[test]
    fn test_is_all_zero_comprehensive() {
        // Test various sizes
        for size in [
            0, 1, 7, 8, 15, 16, 17, 31, 32, 33, 63, 64, 65, 127, 128, 255, 256,
        ] {
            // All zeros
            let zeros = vec![0u8; size];
            assert!(is_all_zero(&zeros), "is_all_zero failed for size {size}");
            assert_eq!(is_all_zero(&zeros), is_all_zero_scalar(&zeros));

            // Single non-zero at start
            if size > 0 {
                let mut data = vec![0u8; size];
                data[0] = 1;
                assert!(
                    !is_all_zero(&data),
                    "is_all_zero false positive for size {size}"
                );
                assert_eq!(is_all_zero(&data), is_all_zero_scalar(&data));
            }

            // Single non-zero at end
            if size > 0 {
                let mut data = vec![0u8; size];
                data[size - 1] = 1;
                assert!(
                    !is_all_zero(&data),
                    "is_all_zero false positive for size {size}"
                );
                assert_eq!(is_all_zero(&data), is_all_zero_scalar(&data));
            }

            // Single non-zero in middle
            if size > 1 {
                let mut data = vec![0u8; size];
                data[size / 2] = 1;
                assert!(
                    !is_all_zero(&data),
                    "is_all_zero false positive for size {size}"
                );
                assert_eq!(is_all_zero(&data), is_all_zero_scalar(&data));
            }

            // All non-zero
            if size > 0 {
                let ones = vec![1u8; size];
                assert!(
                    !is_all_zero(&ones),
                    "is_all_zero false positive for all ones"
                );
                assert_eq!(is_all_zero(&ones), is_all_zero_scalar(&ones));
            }
        }
    }

    /// Stress test with large random-like data
    #[test]
    fn test_simd_large_data() {
        let size = 1024;
        let a: Vec<u8> = (0..size)
            .map(|i| u8::try_from((i * 137 + 42) % 256).unwrap())
            .collect();
        let mut b = a.clone();

        // Modify every 7th element
        for i in (0..size).step_by(7) {
            b[i] = b[i].wrapping_add(1);
        }

        let mut result = vec![0u8; size];
        simd_eq_u8(&a, &b, &mut result);

        for i in 0..size {
            let expected = if a[i] == b[i] { 0xFF } else { 0x00 };
            assert_eq!(result[i], expected, "Large data test failed at index {i}");
        }
    }
}

#[cfg(all(test, not(miri), any(target_arch = "x86_64", target_arch = "aarch64")))]
#[allow(unsafe_code)]
mod register_tests;

#[cfg(test)]
#[test]
fn portable_comparisons_cover_long_blocks_and_every_nonzero_lane() {
    let mut input = [0; 257];
    let zeros = [0; 257];
    let mut out = [0; 257];
    for i in 0..input.len() {
        input[i] = 0x80;
        assert!(!zero_portable(&input));
        assert!(!is_all_zero(&input));
        compare_bytes::<false>(&input, &zeros, &mut out);
        assert_eq!(out[i], 0);
        compare_bytes::<true>(&input, &zeros, &mut out);
        assert_eq!(out[i], 255);
        input[i] = 0;
    }
}
