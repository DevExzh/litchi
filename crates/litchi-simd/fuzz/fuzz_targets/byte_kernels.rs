#![no_main]
#![forbid(unsafe_code)]

use libfuzzer_sys::fuzz_target;
use litchi_simd::{cmp, fmt, xor};

fuzz_target!(|input: &[u8]| {
    let (a, rest) = input.split_at(input.len() / 2);
    let b = &rest[..a.len()];
    let mut mask = vec![0; a.len()];
    cmp::simd_eq_u8(a, b, &mut mask);
    assert!(
        mask.iter()
            .copied()
            .eq(a.iter().zip(b).map(|(x, y)| if x == y { 255 } else { 0 }))
    );
    cmp::simd_ne_u8(a, b, &mut mask);
    assert!(
        mask.iter()
            .copied()
            .eq(a.iter().zip(b).map(|(x, y)| if x != y { 255 } else { 0 }))
    );
    assert_eq!(cmp::is_all_zero(input), input.iter().all(|&x| x == 0));

    if let (Some(src), Some(key)) = (a.first_chunk::<16>(), b.first_chunk::<16>()) {
        let mut dst = [0; 16];
        xor::xor_16_bytes(&mut dst, src, key);
        assert!(
            dst.iter()
                .copied()
                .eq(src.iter().zip(key).map(|(x, y)| x ^ y))
        );
        if let Some(bytes) = a.first_chunk::<32>() {
            let mut out = *bytes;
            xor::xor_32_bytes_inplace(&mut out, key);
            assert!(
                out.iter()
                    .copied()
                    .eq(bytes.iter().zip(key.iter().cycle()).map(|(x, y)| x ^ y))
            );
        }
    }

    let upper = fmt::hex_encode(input);
    let lower = fmt::hex_encode_lower(input);
    assert!(upper.bytes().eq(input.iter().flat_map(|byte| {
        let table = b"0123456789ABCDEF";
        [table[(byte >> 4) as usize], table[(byte & 15) as usize]]
    })));
    assert_eq!(lower, upper.to_ascii_lowercase());
    let separator = ["", ":", "•", "\r\n"][a.len() % 4];
    let joined = fmt::format_hex_with_separator(input, separator);
    if separator.is_empty() || input.is_empty() {
        assert_eq!(joined, upper);
    } else {
        assert!(
            joined
                .split(separator)
                .map(str::as_bytes)
                .eq(upper.as_bytes().chunks(2))
        );
    }
    assert_eq!(
        fmt::decode_pairs(lower.as_bytes().as_chunks::<2>().0).unwrap(),
        input
    );
    let pairs = input.as_chunks::<2>().0;
    let expected: Result<Vec<_>, _> = pairs
        .iter()
        .enumerate()
        .map(|(i, pair)| {
            let digit = |j: usize| {
                char::from(pair[j])
                    .to_digit(16)
                    .ok_or(fmt::InvalidHex(i * 2 + j))
            };
            Ok(((digit(0)? << 4) | digit(1)?) as u8)
        })
        .collect();
    assert_eq!(fmt::decode_pairs(pairs), expected);
});
