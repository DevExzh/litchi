//! Existing imports and macro expansions remain valid for downstream users.

#[test]
fn public_paths() {
    use litchi_core::simd::{cmp, fmt, xor};
    let bytes = [0xab; 16];
    assert_eq!(litchi_core::hex_fmt!(&bytes), "AB".repeat(16));
    assert_eq!(litchi_core::hex_fmt_lower!(&bytes), "ab".repeat(16));
    assert_eq!(fmt::hex_encode(&bytes), "AB".repeat(16));
    let mut result = [0; 16];
    xor::xor_16_bytes(&mut result, &bytes, &bytes);
    assert!(cmp::is_all_zero(&result));
    assert!(cmp::SimdMask::new(1).any());
}
