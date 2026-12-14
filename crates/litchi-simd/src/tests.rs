use super::{positions_with, xml_escape_positions};

#[cfg(any(
    miri,
    not(any(
        target_arch = "x86_64",
        all(target_arch = "aarch64", target_feature = "neon"),
        all(target_arch = "wasm32", target_feature = "simd128")
    ))
))]
use super::backend as portable;

#[cfg(all(
    not(miri),
    any(
        target_arch = "x86_64",
        all(target_arch = "aarch64", target_feature = "neon"),
        all(target_arch = "wasm32", target_feature = "simd128")
    )
))]
#[path = "backend.rs"]
mod portable;

fn reference(bytes: &[u8]) -> impl Iterator<Item = usize> + '_ {
    bytes
        .iter()
        .enumerate()
        .filter_map(|(index, byte)| b"&<>\"'".contains(byte).then_some(index))
}

fn check(bytes: &[u8]) {
    assert!(xml_escape_positions(bytes).eq(reference(bytes)));
    assert!(positions_with(bytes, portable::mask).eq(reference(bytes)));
    #[cfg(all(target_arch = "x86_64", not(miri)))]
    for (name, mask) in super::backend::forced_masks() {
        assert!(positions_with(bytes, mask).eq(reference(bytes)), "{name}");
    }
}

#[test]
fn edges_and_invalid_encodings() {
    let mut data = [b'a'; 257];
    for (at, value) in [
        (0, b'\''),
        (15, b'&'),
        (16, b'<'),
        (31, b'>'),
        (32, b'"'),
        (63, b'&'),
        (64, b'\''),
        (127, b'"'),
        (128, b'<'),
        (255, b'>'),
        (256, b'&'),
    ] {
        data[at] = value;
    }
    // Invalid UTF-8, lone UTF-16 surrogate code units in both byte orders and NUL.
    data[40..52].copy_from_slice(b"\xed\xa0\x80\xff\x00\xd8\xdc\x00\x00\xdc\xd8\x00");
    for n in [0, 1, 15, 16, 31, 32, 63, 64, 65, 128, 129, 256, 257] {
        check(&data[..n]);
    }
}

#[test]
#[cfg_attr(miri, ignore = "exhaustive byte and alignment sweep runs natively")]
fn every_byte_length_and_alignment() {
    let mut data = [0; 257 + 63];
    for byte in 0..=255 {
        data.fill(byte);
        check(&data);
    }
    let mut seed = 0x7fe8_bb35_b91d_1311_u64;
    for len in 0..=257 {
        for start in 0..64 {
            let bytes = &mut data[start..start + len];
            for byte in bytes.iter_mut() {
                seed ^= seed << 13;
                seed ^= seed >> 7;
                seed ^= seed << 17;
                *byte = seed as u8;
            }
            check(bytes);
            for (index, byte) in bytes.iter_mut().enumerate() {
                *byte = b"&<>\"'"[index % 5];
            }
            check(bytes);
        }
    }
}

fn check_binary(a: &[u8], b: &[u8], offset: usize) {
    use crate::{cmp, fmt, xor};
    use alloc::{string::String, vec};
    use core::fmt::Write;

    let mut result = vec![0xaa; offset + a.len() + 1];
    let end = offset + a.len();
    for invert in [false, true] {
        let compare = if invert {
            cmp::simd_ne_u8
        } else {
            cmp::simd_eq_u8
        };
        compare(a, b, &mut result[offset..end]);
        for ((&x, &y), &byte) in a.iter().zip(b).zip(&result[offset..end]) {
            assert_eq!(byte, if (x == y) ^ invert { 255 } else { 0 });
        }
        assert!(result[..offset].iter().all(|&v| v == 0xaa));
        assert_eq!(result[end], 0xaa);
    }
    assert_eq!(cmp::is_all_zero(a), a.iter().all(|&byte| byte == 0));

    for lower in [false, true] {
        let mut expected = String::new();
        for byte in a {
            if lower {
                write!(expected, "{byte:02x}").unwrap();
            } else {
                write!(expected, "{byte:02X}").unwrap();
            }
        }
        let mut actual = String::from("prefix");
        fmt::hex_encode_to_string(a, &mut actual, lower);
        assert_eq!(actual.strip_prefix("prefix"), Some(expected.as_str()));
        #[cfg(all(target_arch = "x86_64", not(miri)))]
        fmt::x86::check_encoders(a, lower, &expected);
        if !lower {
            let delimiter = ["", ":", "·", " ⇢ "][offset % 4];
            let mut joined = String::new();
            for (i, byte) in a.iter().enumerate() {
                if i != 0 {
                    joined.push_str(delimiter);
                }
                write!(joined, "{byte:02X}").unwrap();
            }
            assert_eq!(fmt::format_hex_with_separator(a, delimiter), joined);
        }
        let pairs = expected.as_bytes().as_chunks::<2>().0;
        assert_eq!(fmt::decode_pairs(pairs).unwrap(), a);
    }
    let pairs = a.as_chunks::<2>().0;
    if let Some(index) = pairs
        .as_flattened()
        .iter()
        .position(|b| !b.is_ascii_hexdigit())
    {
        assert_eq!(fmt::decode_pairs(pairs), Err(fmt::InvalidHex(index)));
    }
    if let (Some(src), Some(key)) = (a.first_chunk::<16>(), b.first_chunk::<16>()) {
        xor::xor_16_bytes(&mut result[offset..offset + 16], src, key);
        for i in 0..16 {
            assert_eq!(result[offset + i], a[i] ^ b[i]);
        }
        if let Some(data) = a.first_chunk::<32>() {
            let block = &mut result[offset..offset + 32];
            block.copy_from_slice(data);
            xor::xor_32_bytes_inplace(block, key);
            for i in 0..32 {
                assert_eq!(block[i], data[i] ^ key[i % 16]);
            }
        }
    }
}

#[test]
fn hex_pairs_are_independent_across_vector_boundaries() {
    use crate::fmt;
    use alloc::vec::Vec;

    for input in ["10".repeat(32), "10fEA50b".repeat(17)] {
        let expected: Vec<_> = input
            .as_bytes()
            .chunks_exact(2)
            .map(|pair| {
                let digit = |b| char::from(b).to_digit(16).unwrap() as u8;
                (digit(pair[0]) << 4) | digit(pair[1])
            })
            .collect();
        let pairs = input.as_bytes().as_chunks::<2>().0;
        assert_eq!(fmt::decode_pairs(pairs).unwrap(), expected);
        let upper = input.to_ascii_uppercase();
        let lower = input.to_ascii_lowercase();
        assert_eq!(fmt::hex_encode(&expected), upper);
        assert_eq!(fmt::hex_encode_lower(&expected), lower);
        #[cfg(all(target_arch = "x86_64", not(miri)))]
        {
            fmt::x86::check_encoders(&expected, false, &upper);
            fmt::x86::check_encoders(&expected, true, &lower);
        }
    }
    for offset in [0, 1, 15, 16, 31, 32, 63, 64, 65] {
        let mut pairs = [*b"10"; 34];
        pairs.as_flattened_mut()[offset..].fill(b'g');
        assert_eq!(fmt::decode_pairs(&pairs), Err(fmt::InvalidHex(offset)));
    }
}

#[test]
fn binary_edges() {
    for n in [0, 1, 15, 16, 31, 32, 63, 64, 65, 129, 257] {
        let mut a = [0; 257];
        let mut b = [0; 257];
        for (i, byte) in b.iter_mut().enumerate() {
            *byte = i as u8;
        }
        check_binary(&a[..n], &b[..n], 1);
        a[..14].copy_from_slice(b"\xed\xa0\x80\x00\xd8\xdc\x00\x00\xdc\xd8\x00\x80\x7f\xff");
        check_binary(&a[..n], &b[..n], 3);
    }
}

#[test]
#[cfg_attr(miri, ignore = "full alignment sweep runs natively")]
fn binary_lengths_and_alignments() {
    let mut a = [0; 320];
    let mut b = [0; 320];
    let mut seed = 0x71b0_1692_3431_2331_u64;
    for len in 0..=257 {
        for i in 0..a.len() {
            seed ^= seed << 13;
            seed ^= seed >> 7;
            seed ^= seed << 17;
            a[i] = seed as u8;
            b[i] = if seed & 256 != 0 {
                a[i]
            } else {
                (seed >> 16) as u8
            };
        }
        for start in 0..64 {
            let other = (start * 7) % 64;
            check_binary(
                &a[start..start + len],
                &b[other..other + len],
                (start * 17) % 64,
            );
        }
    }
}
