//! Register operations retained for source compatibility. Each function
//! has the same safety precondition as its platform intrinsic.

#[cfg(target_arch = "x86_64")]
mod x86_impl {
    use core::arch::x86_64::{
        __m128, __m128d, __m128i, __m256, __m256d, __m256i, _CMP_EQ_OQ, _CMP_GE_OQ, _CMP_GT_OQ,
        _CMP_LE_OQ, _CMP_LT_OQ, _CMP_NEQ_OQ, _mm_cmpeq_epi8, _mm_cmpeq_epi16, _mm_cmpeq_epi32,
        _mm_cmpeq_epi64, _mm_cmpeq_pd, _mm_cmpeq_ps, _mm_cmpge_ps, _mm_cmpgt_epi8, _mm_cmpgt_epi16,
        _mm_cmpgt_epi32, _mm_cmpgt_epi64, _mm_cmpgt_pd, _mm_cmpgt_ps, _mm_cmple_ps, _mm_cmplt_epi8,
        _mm_cmplt_epi16, _mm_cmplt_epi32, _mm_cmplt_pd, _mm_cmplt_ps, _mm_cmpneq_pd, _mm_cmpneq_ps,
        _mm_max_epi16, _mm_max_epu8, _mm_max_ps, _mm_min_epi16, _mm_min_epu8, _mm_min_ps,
        _mm_set1_epi8, _mm_set1_epi16, _mm_set1_epi32, _mm_xor_si128, _mm256_cmp_pd, _mm256_cmp_ps,
        _mm256_cmpeq_epi8, _mm256_cmpeq_epi16, _mm256_cmpeq_epi32, _mm256_cmpeq_epi64,
        _mm256_cmpgt_epi8, _mm256_cmpgt_epi16, _mm256_cmpgt_epi32, _mm256_cmpgt_epi64,
        _mm256_max_epi16, _mm256_max_epu8, _mm256_max_ps, _mm256_min_epi16, _mm256_min_epu8,
        _mm256_min_ps, _mm256_set1_epi8, _mm256_set1_epi16, _mm256_set1_epi32, _mm256_xor_si256,
    };
    #[cfg(target_feature = "avx512f")]
    use core::arch::x86_64::{__m512i, __mmask64, _mm512_cmpeq_epi8_mask};

    /// Compare two vectors of u8 for equality (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_u8_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmpeq_epi8(a, b)
    }

    /// Compare two vectors of u8 for equality (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_u8_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_cmpeq_epi8(a, b)
    }

    /// Compare two vectors of u8 for equality (512-bit AVX-512)
    ///
    /// # Safety
    ///
    /// This function requires AVX-512F and AVX-512BW support.
    #[cfg(target_feature = "avx512f")]
    #[target_feature(enable = "avx512f")]
    #[target_feature(enable = "avx512bw")]
    #[inline]
    pub unsafe fn cmp_eq_u8_avx512(a: __m512i, b: __m512i) -> __mmask64 {
        _mm512_cmpeq_epi8_mask(a, b)
    }

    /// Compare two vectors of u16 for equality (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_u16_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmpeq_epi16(a, b)
    }

    /// Compare two vectors of u16 for equality (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_u16_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_cmpeq_epi16(a, b)
    }

    /// Compare two vectors of u32 for equality (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_u32_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmpeq_epi32(a, b)
    }

    /// Compare two vectors of u32 for equality (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_u32_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_cmpeq_epi32(a, b)
    }

    /// Compare two vectors of u64 for equality (128-bit SSE4.1)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE4.1 instructions are available on the target CPU.
    #[target_feature(enable = "sse4.1")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_u64_sse41(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmpeq_epi64(a, b)
    }

    /// Compare two vectors of u64 for equality (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_u64_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_cmpeq_epi64(a, b)
    }

    // Greater than comparisons (signed)

    /// Compare two vectors of i8 for greater than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_i8_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmpgt_epi8(a, b)
    }

    /// Compare two vectors of i8 for greater than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_i8_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_cmpgt_epi8(a, b)
    }

    /// Compare two vectors of i16 for greater than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_i16_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmpgt_epi16(a, b)
    }

    /// Compare two vectors of i16 for greater than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_i16_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_cmpgt_epi16(a, b)
    }

    /// Compare two vectors of i32 for greater than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_i32_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmpgt_epi32(a, b)
    }

    /// Compare two vectors of i32 for greater than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_i32_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_cmpgt_epi32(a, b)
    }

    /// Compare two vectors of i64 for greater than (128-bit SSE4.2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE4.2 instructions are available on the target CPU.
    #[target_feature(enable = "sse4.2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_i64_sse42(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmpgt_epi64(a, b)
    }

    /// Compare two vectors of i64 for greater than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_i64_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_cmpgt_epi64(a, b)
    }

    // Less than comparisons (implemented via greater than with swapped operands)

    /// Compare two vectors of i8 for less than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_i8_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmplt_epi8(a, b)
    }

    /// Compare two vectors of i8 for less than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_i8_avx2(a: __m256i, b: __m256i) -> __m256i {
        // SAFETY: the caller upholds the same AVX2 target-feature contract
        // as `cmp_gt_i8_avx2`.
        unsafe { cmp_gt_i8_avx2(b, a) }
    }

    /// Compare two vectors of i16 for less than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_i16_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmplt_epi16(a, b)
    }

    /// Compare two vectors of i16 for less than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_i16_avx2(a: __m256i, b: __m256i) -> __m256i {
        // SAFETY: the caller upholds the same AVX2 target-feature contract
        // as `cmp_gt_i16_avx2`.
        unsafe { cmp_gt_i16_avx2(b, a) }
    }

    /// Compare two vectors of i32 for less than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_i32_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_cmplt_epi32(a, b)
    }

    /// Compare two vectors of i32 for less than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_i32_avx2(a: __m256i, b: __m256i) -> __m256i {
        // SAFETY: the caller upholds the same AVX2 target-feature contract
        // as `cmp_gt_i32_avx2`.
        unsafe { cmp_gt_i32_avx2(b, a) }
    }

    // Unsigned comparisons (requires XOR trick with sign bit)

    /// Compare two vectors of u8 for greater than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_u8_sse2(a: __m128i, b: __m128i) -> __m128i {
        let sign_bit = _mm_set1_epi8(i8::MIN);
        let a_signed = _mm_xor_si128(a, sign_bit);
        let b_signed = _mm_xor_si128(b, sign_bit);
        _mm_cmpgt_epi8(a_signed, b_signed)
    }

    /// Compare two vectors of u8 for greater than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_u8_avx2(a: __m256i, b: __m256i) -> __m256i {
        let sign_bit = _mm256_set1_epi8(i8::MIN);
        let a_signed = _mm256_xor_si256(a, sign_bit);
        let b_signed = _mm256_xor_si256(b, sign_bit);
        _mm256_cmpgt_epi8(a_signed, b_signed)
    }

    /// Compare two vectors of u16 for greater than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_u16_sse2(a: __m128i, b: __m128i) -> __m128i {
        let sign_bit = _mm_set1_epi16(i16::MIN);
        let a_signed = _mm_xor_si128(a, sign_bit);
        let b_signed = _mm_xor_si128(b, sign_bit);
        _mm_cmpgt_epi16(a_signed, b_signed)
    }

    /// Compare two vectors of u16 for greater than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_u16_avx2(a: __m256i, b: __m256i) -> __m256i {
        let sign_bit = _mm256_set1_epi16(i16::MIN);
        let a_signed = _mm256_xor_si256(a, sign_bit);
        let b_signed = _mm256_xor_si256(b, sign_bit);
        _mm256_cmpgt_epi16(a_signed, b_signed)
    }

    /// Compare two vectors of u32 for greater than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_u32_sse2(a: __m128i, b: __m128i) -> __m128i {
        let sign_bit = _mm_set1_epi32(i32::MIN);
        let a_signed = _mm_xor_si128(a, sign_bit);
        let b_signed = _mm_xor_si128(b, sign_bit);
        _mm_cmpgt_epi32(a_signed, b_signed)
    }

    /// Compare two vectors of u32 for greater than (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_u32_avx2(a: __m256i, b: __m256i) -> __m256i {
        let sign_bit = _mm256_set1_epi32(i32::MIN);
        let a_signed = _mm256_xor_si256(a, sign_bit);
        let b_signed = _mm256_xor_si256(b, sign_bit);
        _mm256_cmpgt_epi32(a_signed, b_signed)
    }

    // Floating-point comparisons

    /// Compare two vectors of f32 for equality (128-bit SSE)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE instructions are available on the target CPU.
    #[target_feature(enable = "sse")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_f32_sse(a: __m128, b: __m128) -> __m128 {
        _mm_cmpeq_ps(a, b)
    }

    /// Compare two vectors of f32 for equality (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_f32_avx(a: __m256, b: __m256) -> __m256 {
        _mm256_cmp_ps::<_CMP_EQ_OQ>(a, b)
    }

    /// Compare two vectors of f32 for not equal (128-bit SSE)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE instructions are available on the target CPU.
    #[target_feature(enable = "sse")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_ne_f32_sse(a: __m128, b: __m128) -> __m128 {
        _mm_cmpneq_ps(a, b)
    }

    /// Compare two vectors of f32 for not equal (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_ne_f32_avx(a: __m256, b: __m256) -> __m256 {
        _mm256_cmp_ps::<_CMP_NEQ_OQ>(a, b)
    }

    /// Compare two vectors of f32 for greater than (128-bit SSE)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE instructions are available on the target CPU.
    #[target_feature(enable = "sse")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_f32_sse(a: __m128, b: __m128) -> __m128 {
        _mm_cmpgt_ps(a, b)
    }

    /// Compare two vectors of f32 for greater than (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_f32_avx(a: __m256, b: __m256) -> __m256 {
        _mm256_cmp_ps::<_CMP_GT_OQ>(a, b)
    }

    /// Compare two vectors of f32 for greater than or equal (128-bit SSE)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE instructions are available on the target CPU.
    #[target_feature(enable = "sse")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_ge_f32_sse(a: __m128, b: __m128) -> __m128 {
        _mm_cmpge_ps(a, b)
    }

    /// Compare two vectors of f32 for greater than or equal (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_ge_f32_avx(a: __m256, b: __m256) -> __m256 {
        _mm256_cmp_ps::<_CMP_GE_OQ>(a, b)
    }

    /// Compare two vectors of f32 for less than (128-bit SSE)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE instructions are available on the target CPU.
    #[target_feature(enable = "sse")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_f32_sse(a: __m128, b: __m128) -> __m128 {
        _mm_cmplt_ps(a, b)
    }

    /// Compare two vectors of f32 for less than (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_f32_avx(a: __m256, b: __m256) -> __m256 {
        _mm256_cmp_ps::<_CMP_LT_OQ>(a, b)
    }

    /// Compare two vectors of f32 for less than or equal (128-bit SSE)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE instructions are available on the target CPU.
    #[target_feature(enable = "sse")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_le_f32_sse(a: __m128, b: __m128) -> __m128 {
        _mm_cmple_ps(a, b)
    }

    /// Compare two vectors of f32 for less than or equal (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_le_f32_avx(a: __m256, b: __m256) -> __m256 {
        _mm256_cmp_ps::<_CMP_LE_OQ>(a, b)
    }

    /// Compare two vectors of f64 for equality (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_f64_sse2(a: __m128d, b: __m128d) -> __m128d {
        _mm_cmpeq_pd(a, b)
    }

    /// Compare two vectors of f64 for equality (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_eq_f64_avx(a: __m256d, b: __m256d) -> __m256d {
        _mm256_cmp_pd::<_CMP_EQ_OQ>(a, b)
    }

    /// Compare two vectors of f64 for not equal (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_ne_f64_sse2(a: __m128d, b: __m128d) -> __m128d {
        _mm_cmpneq_pd(a, b)
    }

    /// Compare two vectors of f64 for not equal (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_ne_f64_avx(a: __m256d, b: __m256d) -> __m256d {
        _mm256_cmp_pd::<_CMP_NEQ_OQ>(a, b)
    }

    /// Compare two vectors of f64 for greater than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_f64_sse2(a: __m128d, b: __m128d) -> __m128d {
        _mm_cmpgt_pd(a, b)
    }

    /// Compare two vectors of f64 for greater than (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_gt_f64_avx(a: __m256d, b: __m256d) -> __m256d {
        _mm256_cmp_pd::<_CMP_GT_OQ>(a, b)
    }

    /// Compare two vectors of f64 for less than (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_f64_sse2(a: __m128d, b: __m128d) -> __m128d {
        _mm_cmplt_pd(a, b)
    }

    /// Compare two vectors of f64 for less than (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn cmp_lt_f64_avx(a: __m256d, b: __m256d) -> __m256d {
        _mm256_cmp_pd::<_CMP_LT_OQ>(a, b)
    }

    // Minimum/Maximum operations

    /// Get minimum of two vectors of u8 (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn min_u8_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_min_epu8(a, b)
    }

    /// Get minimum of two vectors of u8 (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn min_u8_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_min_epu8(a, b)
    }

    /// Get maximum of two vectors of u8 (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn max_u8_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_max_epu8(a, b)
    }

    /// Get maximum of two vectors of u8 (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn max_u8_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_max_epu8(a, b)
    }

    /// Get minimum of two vectors of i16 (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn min_i16_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_min_epi16(a, b)
    }

    /// Get minimum of two vectors of i16 (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn min_i16_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_min_epi16(a, b)
    }

    /// Get maximum of two vectors of i16 (128-bit SSE2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE2 instructions are available on the target CPU.
    #[target_feature(enable = "sse2")]
    #[inline]
    #[must_use]
    pub unsafe fn max_i16_sse2(a: __m128i, b: __m128i) -> __m128i {
        _mm_max_epi16(a, b)
    }

    /// Get maximum of two vectors of i16 (256-bit AVX2)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX2 instructions are available on the target CPU.
    #[target_feature(enable = "avx2")]
    #[inline]
    #[must_use]
    pub unsafe fn max_i16_avx2(a: __m256i, b: __m256i) -> __m256i {
        _mm256_max_epi16(a, b)
    }

    /// Get minimum of two vectors of f32 (128-bit SSE)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE instructions are available on the target CPU.
    #[target_feature(enable = "sse")]
    #[inline]
    #[must_use]
    pub unsafe fn min_f32_sse(a: __m128, b: __m128) -> __m128 {
        _mm_min_ps(a, b)
    }

    /// Get minimum of two vectors of f32 (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn min_f32_avx(a: __m256, b: __m256) -> __m256 {
        _mm256_min_ps(a, b)
    }

    /// Get maximum of two vectors of f32 (128-bit SSE)
    ///
    /// # Safety
    ///
    /// Caller must ensure that SSE instructions are available on the target CPU.
    #[target_feature(enable = "sse")]
    #[inline]
    #[must_use]
    pub unsafe fn max_f32_sse(a: __m128, b: __m128) -> __m128 {
        _mm_max_ps(a, b)
    }

    /// Get maximum of two vectors of f32 (256-bit AVX)
    ///
    /// # Safety
    ///
    /// Caller must ensure that AVX instructions are available on the target CPU.
    #[target_feature(enable = "avx")]
    #[inline]
    #[must_use]
    pub unsafe fn max_f32_avx(a: __m256, b: __m256) -> __m256 {
        _mm256_max_ps(a, b)
    }
}

// ============================================================================
// aarch64 Implementations
// ============================================================================

#[cfg(target_arch = "aarch64")]
mod aarch64_impl {
    //! NEON SIMD implementations for aarch64
    //!
    //! # Safety
    //!
    //! All functions in this module require NEON support, which is available on all
    //! aarch64 platforms. The caller must ensure that input pointers are valid and
    //! properly aligned for SIMD operations.

    use core::arch::aarch64::*;

    // NEON implementations (128-bit)

    /// Compare two vectors of u8 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_u8_neon(a: uint8x16_t, b: uint8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_u8(a, b) }
    }

    /// Compare two vectors of u16 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_u16_neon(a: uint16x8_t, b: uint16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_u16(a, b) }
    }

    /// Compare two vectors of u32 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_u32_neon(a: uint32x4_t, b: uint32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_u32(a, b) }
    }

    /// Compare two vectors of u64 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_u64_neon(a: uint64x2_t, b: uint64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_u64(a, b) }
    }

    /// Compare two vectors of i8 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_i8_neon(a: int8x16_t, b: int8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_s8(a, b) }
    }

    /// Compare two vectors of i16 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_i16_neon(a: int16x8_t, b: int16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_s16(a, b) }
    }

    /// Compare two vectors of i32 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_i32_neon(a: int32x4_t, b: int32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_s32(a, b) }
    }

    /// Compare two vectors of i64 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_i64_neon(a: int64x2_t, b: int64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_s64(a, b) }
    }

    /// Compare two vectors of f32 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_f32_neon(a: float32x4_t, b: float32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_f32(a, b) }
    }

    /// Compare two vectors of f64 for equality (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_eq_f64_neon(a: float64x2_t, b: float64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vceqq_f64(a, b) }
    }

    // Greater than comparisons

    /// Compare two vectors of u8 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_u8_neon(a: uint8x16_t, b: uint8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_u8(a, b) }
    }

    /// Compare two vectors of u16 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_u16_neon(a: uint16x8_t, b: uint16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_u16(a, b) }
    }

    /// Compare two vectors of u32 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_u32_neon(a: uint32x4_t, b: uint32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_u32(a, b) }
    }

    /// Compare two vectors of u64 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_u64_neon(a: uint64x2_t, b: uint64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_u64(a, b) }
    }

    /// Compare two vectors of i8 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_i8_neon(a: int8x16_t, b: int8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_s8(a, b) }
    }

    /// Compare two vectors of i16 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_i16_neon(a: int16x8_t, b: int16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_s16(a, b) }
    }

    /// Compare two vectors of i32 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_i32_neon(a: int32x4_t, b: int32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_s32(a, b) }
    }

    /// Compare two vectors of i64 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_i64_neon(a: int64x2_t, b: int64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_s64(a, b) }
    }

    /// Compare two vectors of f32 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_f32_neon(a: float32x4_t, b: float32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_f32(a, b) }
    }

    /// Compare two vectors of f64 for greater than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_gt_f64_neon(a: float64x2_t, b: float64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgtq_f64(a, b) }
    }

    // Greater than or equal comparisons

    /// Compare two vectors of u8 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_u8_neon(a: uint8x16_t, b: uint8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_u8(a, b) }
    }

    /// Compare two vectors of u16 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_u16_neon(a: uint16x8_t, b: uint16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_u16(a, b) }
    }

    /// Compare two vectors of u32 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_u32_neon(a: uint32x4_t, b: uint32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_u32(a, b) }
    }

    /// Compare two vectors of u64 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_u64_neon(a: uint64x2_t, b: uint64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_u64(a, b) }
    }

    /// Compare two vectors of i8 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_i8_neon(a: int8x16_t, b: int8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_s8(a, b) }
    }

    /// Compare two vectors of i16 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_i16_neon(a: int16x8_t, b: int16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_s16(a, b) }
    }

    /// Compare two vectors of i32 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_i32_neon(a: int32x4_t, b: int32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_s32(a, b) }
    }

    /// Compare two vectors of i64 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_i64_neon(a: int64x2_t, b: int64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_s64(a, b) }
    }

    /// Compare two vectors of f32 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_f32_neon(a: float32x4_t, b: float32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_f32(a, b) }
    }

    /// Compare two vectors of f64 for greater than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_ge_f64_neon(a: float64x2_t, b: float64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcgeq_f64(a, b) }
    }

    // Less than comparisons

    /// Compare two vectors of u8 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_u8_neon(a: uint8x16_t, b: uint8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_u8(a, b) }
    }

    /// Compare two vectors of u16 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_u16_neon(a: uint16x8_t, b: uint16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_u16(a, b) }
    }

    /// Compare two vectors of u32 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_u32_neon(a: uint32x4_t, b: uint32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_u32(a, b) }
    }

    /// Compare two vectors of u64 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_u64_neon(a: uint64x2_t, b: uint64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_u64(a, b) }
    }

    /// Compare two vectors of i8 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_i8_neon(a: int8x16_t, b: int8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_s8(a, b) }
    }

    /// Compare two vectors of i16 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_i16_neon(a: int16x8_t, b: int16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_s16(a, b) }
    }

    /// Compare two vectors of i32 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_i32_neon(a: int32x4_t, b: int32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_s32(a, b) }
    }

    /// Compare two vectors of i64 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_i64_neon(a: int64x2_t, b: int64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_s64(a, b) }
    }

    /// Compare two vectors of f32 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_f32_neon(a: float32x4_t, b: float32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_f32(a, b) }
    }

    /// Compare two vectors of f64 for less than (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_lt_f64_neon(a: float64x2_t, b: float64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcltq_f64(a, b) }
    }

    // Less than or equal comparisons

    /// Compare two vectors of u8 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_u8_neon(a: uint8x16_t, b: uint8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_u8(a, b) }
    }

    /// Compare two vectors of u16 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_u16_neon(a: uint16x8_t, b: uint16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_u16(a, b) }
    }

    /// Compare two vectors of u32 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_u32_neon(a: uint32x4_t, b: uint32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_u32(a, b) }
    }

    /// Compare two vectors of u64 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_u64_neon(a: uint64x2_t, b: uint64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_u64(a, b) }
    }

    /// Compare two vectors of i8 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_i8_neon(a: int8x16_t, b: int8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_s8(a, b) }
    }

    /// Compare two vectors of i16 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_i16_neon(a: int16x8_t, b: int16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_s16(a, b) }
    }

    /// Compare two vectors of i32 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_i32_neon(a: int32x4_t, b: int32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_s32(a, b) }
    }

    /// Compare two vectors of i64 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_i64_neon(a: int64x2_t, b: int64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_s64(a, b) }
    }

    /// Compare two vectors of f32 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_f32_neon(a: float32x4_t, b: float32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_f32(a, b) }
    }

    /// Compare two vectors of f64 for less than or equal (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn cmp_le_f64_neon(a: float64x2_t, b: float64x2_t) -> uint64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vcleq_f64(a, b) }
    }

    // Minimum/Maximum operations

    /// Get minimum of two vectors of u8 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn min_u8_neon(a: uint8x16_t, b: uint8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vminq_u8(a, b) }
    }

    /// Get maximum of two vectors of u8 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn max_u8_neon(a: uint8x16_t, b: uint8x16_t) -> uint8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vmaxq_u8(a, b) }
    }

    /// Get minimum of two vectors of u16 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn min_u16_neon(a: uint16x8_t, b: uint16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vminq_u16(a, b) }
    }

    /// Get maximum of two vectors of u16 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn max_u16_neon(a: uint16x8_t, b: uint16x8_t) -> uint16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vmaxq_u16(a, b) }
    }

    /// Get minimum of two vectors of u32 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn min_u32_neon(a: uint32x4_t, b: uint32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vminq_u32(a, b) }
    }

    /// Get maximum of two vectors of u32 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn max_u32_neon(a: uint32x4_t, b: uint32x4_t) -> uint32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vmaxq_u32(a, b) }
    }

    /// Get minimum of two vectors of i8 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn min_i8_neon(a: int8x16_t, b: int8x16_t) -> int8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vminq_s8(a, b) }
    }

    /// Get maximum of two vectors of i8 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn max_i8_neon(a: int8x16_t, b: int8x16_t) -> int8x16_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vmaxq_s8(a, b) }
    }

    /// Get minimum of two vectors of i16 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn min_i16_neon(a: int16x8_t, b: int16x8_t) -> int16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vminq_s16(a, b) }
    }

    /// Get maximum of two vectors of i16 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn max_i16_neon(a: int16x8_t, b: int16x8_t) -> int16x8_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vmaxq_s16(a, b) }
    }

    /// Get minimum of two vectors of i32 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn min_i32_neon(a: int32x4_t, b: int32x4_t) -> int32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vminq_s32(a, b) }
    }

    /// Get maximum of two vectors of i32 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn max_i32_neon(a: int32x4_t, b: int32x4_t) -> int32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vmaxq_s32(a, b) }
    }

    /// Get minimum of two vectors of f32 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn min_f32_neon(a: float32x4_t, b: float32x4_t) -> float32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vminq_f32(a, b) }
    }

    /// Get maximum of two vectors of f32 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn max_f32_neon(a: float32x4_t, b: float32x4_t) -> float32x4_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vmaxq_f32(a, b) }
    }

    /// Get minimum of two vectors of f64 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn min_f64_neon(a: float64x2_t, b: float64x2_t) -> float64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vminq_f64(a, b) }
    }

    /// Get maximum of two vectors of f64 (128-bit NEON)
    ///
    /// # Safety
    /// The caller must support NEON.
    #[inline]
    pub unsafe fn max_f64_neon(a: float64x2_t, b: float64x2_t) -> float64x2_t {
        // SAFETY: Caller ensures NEON support
        unsafe { vmaxq_f64(a, b) }
    }

    // ============================================================================
    // SVE (Scalable Vector Extension) Implementations
    // ============================================================================
    //
    // SVE provides scalable vector lengths from 128 to 2048 bits, determined at runtime.
    // Unlike fixed-width NEON, SVE operations use predicate masks for conditional execution.

    #[cfg(target_feature = "sve")]
    mod sve_impl {
        use super::*;

        /// Compare two SVE vectors of u8 for equality
        ///
        /// # Safety
        ///
        /// Requires SVE support. The vector length is determined at runtime.
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_u8_sve(a: svuint8_t, b: svuint8_t) -> svbool_t {
            // SAFETY: Caller ensures SVE support
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svcmpeq_u8(pg, a, b)
            }
        }

        /// Compare two SVE vectors of u16 for equality
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_u16_sve(a: svuint16_t, b: svuint16_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svcmpeq_u16(pg, a, b)
            }
        }

        /// Compare two SVE vectors of u32 for equality
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_u32_sve(a: svuint32_t, b: svuint32_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svcmpeq_u32(pg, a, b)
            }
        }

        /// Compare two SVE vectors of u64 for equality
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_u64_sve(a: svuint64_t, b: svuint64_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svcmpeq_u64(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i8 for equality
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_i8_sve(a: svint8_t, b: svint8_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svcmpeq_s8(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i16 for equality
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_i16_sve(a: svint16_t, b: svint16_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svcmpeq_s16(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i32 for equality
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_i32_sve(a: svint32_t, b: svint32_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svcmpeq_s32(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i64 for equality
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_i64_sve(a: svint64_t, b: svint64_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svcmpeq_s64(pg, a, b)
            }
        }

        /// Compare two SVE vectors of f32 for equality
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_f32_sve(a: svfloat32_t, b: svfloat32_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svcmpeq_f32(pg, a, b)
            }
        }

        /// Compare two SVE vectors of f64 for equality
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_eq_f64_sve(a: svfloat64_t, b: svfloat64_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svcmpeq_f64(pg, a, b)
            }
        }

        // Greater than comparisons

        /// Compare two SVE vectors of u8 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_u8_sve(a: svuint8_t, b: svuint8_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svcmpgt_u8(pg, a, b)
            }
        }

        /// Compare two SVE vectors of u16 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_u16_sve(a: svuint16_t, b: svuint16_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svcmpgt_u16(pg, a, b)
            }
        }

        /// Compare two SVE vectors of u32 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_u32_sve(a: svuint32_t, b: svuint32_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svcmpgt_u32(pg, a, b)
            }
        }

        /// Compare two SVE vectors of u64 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_u64_sve(a: svuint64_t, b: svuint64_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svcmpgt_u64(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i8 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_i8_sve(a: svint8_t, b: svint8_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svcmpgt_s8(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i16 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_i16_sve(a: svint16_t, b: svint16_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svcmpgt_s16(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i32 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_i32_sve(a: svint32_t, b: svint32_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svcmpgt_s32(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i64 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_i64_sve(a: svint64_t, b: svint64_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svcmpgt_s64(pg, a, b)
            }
        }

        /// Compare two SVE vectors of f32 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_f32_sve(a: svfloat32_t, b: svfloat32_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svcmpgt_f32(pg, a, b)
            }
        }

        /// Compare two SVE vectors of f64 for greater than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_gt_f64_sve(a: svfloat64_t, b: svfloat64_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svcmpgt_f64(pg, a, b)
            }
        }

        // Greater than or equal comparisons

        /// Compare two SVE vectors of u8 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_u8_sve(a: svuint8_t, b: svuint8_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svcmpge_u8(pg, a, b)
            }
        }

        /// Compare two SVE vectors of u16 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_u16_sve(a: svuint16_t, b: svuint16_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svcmpge_u16(pg, a, b)
            }
        }

        /// Compare two SVE vectors of u32 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_u32_sve(a: svuint32_t, b: svuint32_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svcmpge_u32(pg, a, b)
            }
        }

        /// Compare two SVE vectors of u64 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_u64_sve(a: svuint64_t, b: svuint64_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svcmpge_u64(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i8 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_i8_sve(a: svint8_t, b: svint8_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svcmpge_s8(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i16 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_i16_sve(a: svint16_t, b: svint16_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svcmpge_s16(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i32 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_i32_sve(a: svint32_t, b: svint32_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svcmpge_s32(pg, a, b)
            }
        }

        /// Compare two SVE vectors of i64 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_i64_sve(a: svint64_t, b: svint64_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svcmpge_s64(pg, a, b)
            }
        }

        /// Compare two SVE vectors of f32 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_f32_sve(a: svfloat32_t, b: svfloat32_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svcmpge_f32(pg, a, b)
            }
        }

        /// Compare two SVE vectors of f64 for greater than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_ge_f64_sve(a: svfloat64_t, b: svfloat64_t) -> svbool_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svcmpge_f64(pg, a, b)
            }
        }

        // Less than comparisons (implemented via greater than with swapped operands)

        /// Compare two SVE vectors of u8 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_u8_sve(a: svuint8_t, b: svuint8_t) -> svbool_t {
            unsafe { cmp_gt_u8_sve(b, a) }
        }

        /// Compare two SVE vectors of u16 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_u16_sve(a: svuint16_t, b: svuint16_t) -> svbool_t {
            unsafe { cmp_gt_u16_sve(b, a) }
        }

        /// Compare two SVE vectors of u32 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_u32_sve(a: svuint32_t, b: svuint32_t) -> svbool_t {
            unsafe { cmp_gt_u32_sve(b, a) }
        }

        /// Compare two SVE vectors of u64 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_u64_sve(a: svuint64_t, b: svuint64_t) -> svbool_t {
            unsafe { cmp_gt_u64_sve(b, a) }
        }

        /// Compare two SVE vectors of i8 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_i8_sve(a: svint8_t, b: svint8_t) -> svbool_t {
            unsafe { cmp_gt_i8_sve(b, a) }
        }

        /// Compare two SVE vectors of i16 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_i16_sve(a: svint16_t, b: svint16_t) -> svbool_t {
            unsafe { cmp_gt_i16_sve(b, a) }
        }

        /// Compare two SVE vectors of i32 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_i32_sve(a: svint32_t, b: svint32_t) -> svbool_t {
            unsafe { cmp_gt_i32_sve(b, a) }
        }

        /// Compare two SVE vectors of i64 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_i64_sve(a: svint64_t, b: svint64_t) -> svbool_t {
            unsafe { cmp_gt_i64_sve(b, a) }
        }

        /// Compare two SVE vectors of f32 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_f32_sve(a: svfloat32_t, b: svfloat32_t) -> svbool_t {
            unsafe { cmp_gt_f32_sve(b, a) }
        }

        /// Compare two SVE vectors of f64 for less than
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_lt_f64_sve(a: svfloat64_t, b: svfloat64_t) -> svbool_t {
            unsafe { cmp_gt_f64_sve(b, a) }
        }

        // Less than or equal comparisons

        /// Compare two SVE vectors of u8 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_u8_sve(a: svuint8_t, b: svuint8_t) -> svbool_t {
            unsafe { cmp_ge_u8_sve(b, a) }
        }

        /// Compare two SVE vectors of u16 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_u16_sve(a: svuint16_t, b: svuint16_t) -> svbool_t {
            unsafe { cmp_ge_u16_sve(b, a) }
        }

        /// Compare two SVE vectors of u32 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_u32_sve(a: svuint32_t, b: svuint32_t) -> svbool_t {
            unsafe { cmp_ge_u32_sve(b, a) }
        }

        /// Compare two SVE vectors of u64 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_u64_sve(a: svuint64_t, b: svuint64_t) -> svbool_t {
            unsafe { cmp_ge_u64_sve(b, a) }
        }

        /// Compare two SVE vectors of i8 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_i8_sve(a: svint8_t, b: svint8_t) -> svbool_t {
            unsafe { cmp_ge_i8_sve(b, a) }
        }

        /// Compare two SVE vectors of i16 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_i16_sve(a: svint16_t, b: svint16_t) -> svbool_t {
            unsafe { cmp_ge_i16_sve(b, a) }
        }

        /// Compare two SVE vectors of i32 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_i32_sve(a: svint32_t, b: svint32_t) -> svbool_t {
            unsafe { cmp_ge_i32_sve(b, a) }
        }

        /// Compare two SVE vectors of i64 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_i64_sve(a: svint64_t, b: svint64_t) -> svbool_t {
            unsafe { cmp_ge_i64_sve(b, a) }
        }

        /// Compare two SVE vectors of f32 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_f32_sve(a: svfloat32_t, b: svfloat32_t) -> svbool_t {
            unsafe { cmp_ge_f32_sve(b, a) }
        }

        /// Compare two SVE vectors of f64 for less than or equal
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn cmp_le_f64_sve(a: svfloat64_t, b: svfloat64_t) -> svbool_t {
            unsafe { cmp_ge_f64_sve(b, a) }
        }

        // Minimum/Maximum operations

        /// Get minimum of two SVE vectors of u8
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn min_u8_sve(a: svuint8_t, b: svuint8_t) -> svuint8_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svmin_u8_z(pg, a, b)
            }
        }

        /// Get maximum of two SVE vectors of u8
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn max_u8_sve(a: svuint8_t, b: svuint8_t) -> svuint8_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svmax_u8_z(pg, a, b)
            }
        }

        /// Get minimum of two SVE vectors of u16
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn min_u16_sve(a: svuint16_t, b: svuint16_t) -> svuint16_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svmin_u16_z(pg, a, b)
            }
        }

        /// Get maximum of two SVE vectors of u16
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn max_u16_sve(a: svuint16_t, b: svuint16_t) -> svuint16_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svmax_u16_z(pg, a, b)
            }
        }

        /// Get minimum of two SVE vectors of u32
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn min_u32_sve(a: svuint32_t, b: svuint32_t) -> svuint32_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svmin_u32_z(pg, a, b)
            }
        }

        /// Get maximum of two SVE vectors of u32
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn max_u32_sve(a: svuint32_t, b: svuint32_t) -> svuint32_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svmax_u32_z(pg, a, b)
            }
        }

        /// Get minimum of two SVE vectors of i8
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn min_i8_sve(a: svint8_t, b: svint8_t) -> svint8_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svmin_s8_z(pg, a, b)
            }
        }

        /// Get maximum of two SVE vectors of i8
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn max_i8_sve(a: svint8_t, b: svint8_t) -> svint8_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                svmax_s8_z(pg, a, b)
            }
        }

        /// Get minimum of two SVE vectors of i16
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn min_i16_sve(a: svint16_t, b: svint16_t) -> svint16_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svmin_s16_z(pg, a, b)
            }
        }

        /// Get maximum of two SVE vectors of i16
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn max_i16_sve(a: svint16_t, b: svint16_t) -> svint16_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b16();
                svmax_s16_z(pg, a, b)
            }
        }

        /// Get minimum of two SVE vectors of i32
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn min_i32_sve(a: svint32_t, b: svint32_t) -> svint32_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svmin_s32_z(pg, a, b)
            }
        }

        /// Get maximum of two SVE vectors of i32
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn max_i32_sve(a: svint32_t, b: svint32_t) -> svint32_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svmax_s32_z(pg, a, b)
            }
        }

        /// Get minimum of two SVE vectors of f32
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn min_f32_sve(a: svfloat32_t, b: svfloat32_t) -> svfloat32_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svmin_f32_z(pg, a, b)
            }
        }

        /// Get maximum of two SVE vectors of f32
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn max_f32_sve(a: svfloat32_t, b: svfloat32_t) -> svfloat32_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b32();
                svmax_f32_z(pg, a, b)
            }
        }

        /// Get minimum of two SVE vectors of f64
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn min_f64_sve(a: svfloat64_t, b: svfloat64_t) -> svfloat64_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svmin_f64_z(pg, a, b)
            }
        }

        /// Get maximum of two SVE vectors of f64
        ///
        /// # Safety
        /// The caller must support SVE.
        #[target_feature(enable = "sve")]
        #[inline]
        pub unsafe fn max_f64_sve(a: svfloat64_t, b: svfloat64_t) -> svfloat64_t {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b64();
                svmax_f64_z(pg, a, b)
            }
        }
    }

    #[cfg(target_feature = "sve")]
    pub use sve_impl::*;

    // ============================================================================
    // SVE2 (Scalable Vector Extension 2) Implementations
    // ============================================================================
    //
    // SVE2 builds upon SVE with additional instructions for DSP, multimedia,
    // and general-purpose processing.

    #[cfg(target_feature = "sve2")]
    mod sve2_impl {
        use super::*;

        // SVE2 adds more advanced operations like complex arithmetic, saturating operations,
        // and additional integer operations. For basic comparisons, we can reuse SVE
        // implementations, but SVE2 enables more optimizations for specific use cases.

        /// Check if a byte array contains only ASCII characters using SVE2
        ///
        /// This leverages SVE2's enhanced bit manipulation capabilities.
        ///
        /// # Safety
        /// The caller must support SVE2.
        #[target_feature(enable = "sve2")]
        #[inline]
        pub unsafe fn is_ascii_sve2(bytes: &[u8]) -> bool {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                let ascii_mask = svdup_u8(0x80);
                let mut i = 0;

                while i < bytes.len() {
                    let pg_active = svwhilelt_b8_u64(i as u64, bytes.len() as u64);

                    let data = svld1_u8(pg_active, bytes.as_ptr().add(i));
                    let non_ascii = svtst_u8(pg_active, data, ascii_mask);

                    if svptest_any(pg, non_ascii) {
                        return false;
                    }

                    i += svcntb() as usize;
                }

                true
            }
        }

        /// Count matching bytes using SVE2 histogram operations
        ///
        /// This can be more efficient than NEON for large inputs.
        ///
        /// # Safety
        /// The caller must support SVE2.
        #[target_feature(enable = "sve2")]
        #[inline]
        pub unsafe fn count_byte_sve2(bytes: &[u8], target: u8) -> usize {
            // SAFETY: the caller supplies the vector extension required by this function.
            unsafe {
                let pg = svptrue_b8();
                let target_vec = svdup_u8(target);
                let mut count = 0usize;
                let mut i = 0;

                while i < bytes.len() {
                    let pg_active = svwhilelt_b8_u64(i as u64, bytes.len() as u64);
                    let data = svld1_u8(pg_active, bytes.as_ptr().add(i));
                    let matches = svcmpeq_u8(pg_active, data, target_vec);

                    // Count the number of true predicates
                    count += svcntp_b8(pg, matches) as usize;

                    i += svcntb() as usize;
                }

                count
            }
        }
    }

    #[cfg(target_feature = "sve2")]
    pub use sve2_impl::*;
}

#[cfg(target_arch = "aarch64")]
pub use aarch64_impl::*;
#[cfg(target_arch = "x86_64")]
pub use x86_impl::*;
