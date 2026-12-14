//! Existing imports and macro expansions remain valid for downstream users.

#[test]
fn formatting_imports_leave_local_decoder_names_unambiguous() {
    mod local {
        pub(super) struct InvalidHex;
        pub(super) fn decode_pairs() -> InvalidHex {
            InvalidHex
        }
    }

    use litchi_core::simd::fmt::*;
    use local::*;

    let _: InvalidHex = decode_pairs();
    assert_eq!(hex_encode(&[0x10]), "10");
}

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
