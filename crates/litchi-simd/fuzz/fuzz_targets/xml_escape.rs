#![no_main]
#![forbid(unsafe_code)]

use libfuzzer_sys::fuzz_target;

fuzz_target!(|data: &[u8]| {
    let expected = data
        .iter()
        .enumerate()
        .filter_map(|(index, byte)| b"&<>\"'".contains(byte).then_some(index));
    assert!(litchi_simd::xml_escape_positions(data).eq(expected));
});
