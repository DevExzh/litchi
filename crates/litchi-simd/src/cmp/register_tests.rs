//! Compare every fixed-width register operation against scalar lanes.
use super::*;

macro_rules! check {
    ($ty:ty, $lanes:expr, $v:ty, $out:ty, $($op:ident => $f:ident),+) => {{
        for shift in 0..=7 {
            let a: [$ty; $lanes] = core::array::from_fn(|i| ((i + shift) * 53) as $ty);
            let b: [$ty; $lanes] = core::array::from_fn(|i| (if i % 3 == 0 {i+shift} else {9-i%8} * 53) as $ty);
            $(
                // SAFETY: the enclosing function checks the instruction set.
                // Vector values and lane arrays have identical size, and
                // integer and floating-point lanes accept every bit pattern.
                let actual: [$ty; $lanes] = unsafe {
                    let v = $f(core::mem::transmute::<[$ty;$lanes],$v>(a),
                               core::mem::transmute::<[$ty;$lanes],$v>(b));
                    core::mem::transmute::<$out,[$ty;$lanes]>(v)
                };
                for i in 0..$lanes {
                    expected!($op, a[i], b[i], actual[i], stringify!($f));
                }
            )+
        }
    }};
}

macro_rules! expected {
    (min,$a:expr,$b:expr,$r:expr,$name:expr) => {
        assert_eq!($r, $a.min($b), "{}", $name)
    };
    (max,$a:expr,$b:expr,$r:expr,$name:expr) => {
        assert_eq!($r, $a.max($b), "{}", $name)
    };
    ($op:ident,$a:expr,$b:expr,$r:expr,$name:expr) => {{
        let yes = $a.$op(&$b);
        assert!(
            $r.to_ne_bytes()
                .iter()
                .all(|&x| x == if yes { 255 } else { 0 }),
            "{}",
            $name
        );
    }};
}

#[cfg(target_arch = "x86_64")]
#[test]
fn x86_64_lanes() {
    use core::arch::x86_64::*;
    if std::is_x86_feature_detected!("avx") {
        check!(f32, 8, __m256, __m256, eq => cmp_eq_f32_avx, ne => cmp_ne_f32_avx, gt => cmp_gt_f32_avx, ge => cmp_ge_f32_avx, lt => cmp_lt_f32_avx, le => cmp_le_f32_avx, min => min_f32_avx, max => max_f32_avx);
        check!(f64, 4, __m256d, __m256d, eq => cmp_eq_f64_avx, ne => cmp_ne_f64_avx, gt => cmp_gt_f64_avx, lt => cmp_lt_f64_avx);
    }
    if std::is_x86_feature_detected!("avx2") {
        check!(u8, 32, __m256i, __m256i, eq => cmp_eq_u8_avx2, gt => cmp_gt_u8_avx2, min => min_u8_avx2, max => max_u8_avx2);
        check!(u16, 16, __m256i, __m256i, eq => cmp_eq_u16_avx2, gt => cmp_gt_u16_avx2);
        check!(u32, 8, __m256i, __m256i, eq => cmp_eq_u32_avx2, gt => cmp_gt_u32_avx2);
        check!(u64, 4, __m256i, __m256i, eq => cmp_eq_u64_avx2);
        check!(i8, 32, __m256i, __m256i, gt => cmp_gt_i8_avx2, lt => cmp_lt_i8_avx2);
        check!(i16, 16, __m256i, __m256i, gt => cmp_gt_i16_avx2, lt => cmp_lt_i16_avx2, min => min_i16_avx2, max => max_i16_avx2);
        check!(i32, 8, __m256i, __m256i, gt => cmp_gt_i32_avx2, lt => cmp_lt_i32_avx2);
        check!(i64, 4, __m256i, __m256i, gt => cmp_gt_i64_avx2);
    }
    if std::is_x86_feature_detected!("sse") {
        check!(f32, 4, __m128, __m128, eq => cmp_eq_f32_sse, ne => cmp_ne_f32_sse, gt => cmp_gt_f32_sse, ge => cmp_ge_f32_sse, lt => cmp_lt_f32_sse, le => cmp_le_f32_sse, min => min_f32_sse, max => max_f32_sse);
    }
    if std::is_x86_feature_detected!("sse2") {
        check!(u8, 16, __m128i, __m128i, eq => cmp_eq_u8_sse2, gt => cmp_gt_u8_sse2, min => min_u8_sse2, max => max_u8_sse2);
        check!(u16, 8, __m128i, __m128i, eq => cmp_eq_u16_sse2, gt => cmp_gt_u16_sse2);
        check!(u32, 4, __m128i, __m128i, eq => cmp_eq_u32_sse2, gt => cmp_gt_u32_sse2);
        check!(i8, 16, __m128i, __m128i, gt => cmp_gt_i8_sse2, lt => cmp_lt_i8_sse2);
        check!(i16, 8, __m128i, __m128i, gt => cmp_gt_i16_sse2, lt => cmp_lt_i16_sse2, min => min_i16_sse2, max => max_i16_sse2);
        check!(i32, 4, __m128i, __m128i, gt => cmp_gt_i32_sse2, lt => cmp_lt_i32_sse2);
        check!(f64, 2, __m128d, __m128d, eq => cmp_eq_f64_sse2, ne => cmp_ne_f64_sse2, gt => cmp_gt_f64_sse2, lt => cmp_lt_f64_sse2);
    }
    if std::is_x86_feature_detected!("sse4.1") {
        check!(u64, 2, __m128i, __m128i, eq => cmp_eq_u64_sse41);
    }
    if std::is_x86_feature_detected!("sse4.2") {
        check!(i64, 2, __m128i, __m128i, gt => cmp_gt_i64_sse42);
    }
}
#[cfg(target_arch = "aarch64")]
#[test]
fn aarch64_lanes() {
    use core::arch::aarch64::*;
    if std::arch::is_aarch64_feature_detected!("neon") {
        check!(u8, 16, uint8x16_t, uint8x16_t, eq => cmp_eq_u8_neon, gt => cmp_gt_u8_neon, ge => cmp_ge_u8_neon, lt => cmp_lt_u8_neon, le => cmp_le_u8_neon, min => min_u8_neon, max => max_u8_neon);
        check!(u16, 8, uint16x8_t, uint16x8_t, eq => cmp_eq_u16_neon, gt => cmp_gt_u16_neon, ge => cmp_ge_u16_neon, lt => cmp_lt_u16_neon, le => cmp_le_u16_neon, min => min_u16_neon, max => max_u16_neon);
        check!(u32, 4, uint32x4_t, uint32x4_t, eq => cmp_eq_u32_neon, gt => cmp_gt_u32_neon, ge => cmp_ge_u32_neon, lt => cmp_lt_u32_neon, le => cmp_le_u32_neon, min => min_u32_neon, max => max_u32_neon);
        check!(u64, 2, uint64x2_t, uint64x2_t, eq => cmp_eq_u64_neon, gt => cmp_gt_u64_neon, ge => cmp_ge_u64_neon, lt => cmp_lt_u64_neon, le => cmp_le_u64_neon);
        check!(i8, 16, int8x16_t, uint8x16_t, eq => cmp_eq_i8_neon, gt => cmp_gt_i8_neon, ge => cmp_ge_i8_neon, lt => cmp_lt_i8_neon, le => cmp_le_i8_neon);
        check!(i16, 8, int16x8_t, uint16x8_t, eq => cmp_eq_i16_neon, gt => cmp_gt_i16_neon, ge => cmp_ge_i16_neon, lt => cmp_lt_i16_neon, le => cmp_le_i16_neon);
        check!(i32, 4, int32x4_t, uint32x4_t, eq => cmp_eq_i32_neon, gt => cmp_gt_i32_neon, ge => cmp_ge_i32_neon, lt => cmp_lt_i32_neon, le => cmp_le_i32_neon);
        check!(i64, 2, int64x2_t, uint64x2_t, eq => cmp_eq_i64_neon, gt => cmp_gt_i64_neon, ge => cmp_ge_i64_neon, lt => cmp_lt_i64_neon, le => cmp_le_i64_neon);
        check!(f32, 4, float32x4_t, uint32x4_t, eq => cmp_eq_f32_neon, gt => cmp_gt_f32_neon, ge => cmp_ge_f32_neon, lt => cmp_lt_f32_neon, le => cmp_le_f32_neon);
        check!(f64, 2, float64x2_t, uint64x2_t, eq => cmp_eq_f64_neon, gt => cmp_gt_f64_neon, ge => cmp_ge_f64_neon, lt => cmp_lt_f64_neon, le => cmp_le_f64_neon);
        check!(i8, 16, int8x16_t, int8x16_t, min => min_i8_neon, max => max_i8_neon);
        check!(i16, 8, int16x8_t, int16x8_t, min => min_i16_neon, max => max_i16_neon);
        check!(i32, 4, int32x4_t, int32x4_t, min => min_i32_neon, max => max_i32_neon);
        check!(f32, 4, float32x4_t, float32x4_t, min => min_f32_neon, max => max_f32_neon);
        check!(f64, 2, float64x2_t, float64x2_t, min => min_f64_neon, max => max_f64_neon);
    }
}

#[cfg(all(target_arch = "x86_64", target_feature = "avx512f"))]
#[test]
fn avx512_byte_mask() {
    if std::is_x86_feature_detected!("avx512bw") {
        for i in 0..64 {
            let mut data = [0_u8; 64];
            data[i] = 1;
            // SAFETY: AVX-512BW is available and both vectors are 64 bytes.
            let mask = unsafe {
                cmp_eq_u8_avx512(
                    core::mem::zeroed(),
                    core::mem::transmute::<[u8; 64], core::arch::x86_64::__m512i>(data),
                )
            };
            assert_eq!(mask, !(1 << i));
        }
    }
}
