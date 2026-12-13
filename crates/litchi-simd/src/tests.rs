use super::{positions_with, xml_escape_positions};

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
