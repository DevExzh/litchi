//! Sixteen input bytes generate two interleaved vectors of ASCII digits.
use alloc::string::String;

pub(super) fn append(block: &[u8; 16], lowercase: bool, output: &mut String) {
    let table = if lowercase {
        super::HEX_CHARS_LOWER
    } else {
        super::HEX_CHARS
    };
    // SAFETY: the module is compiled only with the target feature enabled.
    // Both tables contain only ASCII digits, and every stored byte comes
    // from that table.
    unsafe {
        let bytes = digits(block, table);
        output.push_str(core::str::from_utf8_unchecked(&bytes));
    }
}

#[cfg(target_arch = "aarch64")]
#[target_feature(enable = "neon")]
fn digits(block: &[u8; 16], table: &[u8; 16]) -> [u8; 32] {
    use core::arch::aarch64::*;
    let mut out = [0; 32];
    // SAFETY: each input is 16 bytes and the interleaved store writes
    // exactly 32 bytes. Neither operation requires alignment.
    unsafe {
        let bytes = vld1q_u8(block.as_ptr());
        let lut = vld1q_u8(table.as_ptr());
        let high = vqtbl1q_u8(lut, vshrq_n_u8(bytes, 4));
        let low = vqtbl1q_u8(lut, vandq_u8(bytes, vdupq_n_u8(15)));
        vst2q_u8(out.as_mut_ptr(), uint8x16x2_t(high, low));
    }
    out
}

#[cfg(target_arch = "wasm32")]
fn digits(block: &[u8; 16], table: &[u8; 16]) -> [u8; 32] {
    use core::arch::wasm32::*;
    let mut out = [0; 32];
    // SAFETY: both unaligned loads are 16 bytes and the stores fill
    // disjoint 16-byte halves of the output.
    unsafe {
        let bytes = v128_load(block.as_ptr().cast());
        let lut = v128_load(table.as_ptr().cast());
        let high = i8x16_swizzle(lut, u8x16_shr(bytes, 4));
        let low = i8x16_swizzle(lut, v128_and(bytes, u8x16_splat(15)));
        let a = i8x16_shuffle::<0, 16, 1, 17, 2, 18, 3, 19, 4, 20, 5, 21, 6, 22, 7, 23>(high, low);
        let b = i8x16_shuffle::<8, 24, 9, 25, 10, 26, 11, 27, 12, 28, 13, 29, 14, 30, 15, 31>(
            high, low,
        );
        v128_store(out.as_mut_ptr().cast(), a);
        v128_store(out.as_mut_ptr().add(16).cast(), b);
    }
    out
}
