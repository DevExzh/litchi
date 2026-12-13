#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_iwa_core::{SnappyLimits, SnappyStream};

fuzz_target!(|data: &[u8]| {
    if data.len() > 8192 {
        return;
    }
    let limits = SnappyLimits::new(1024, 8192).unwrap();
    let frames = SnappyStream::compress(data, limits).unwrap();
    assert_eq!(
        SnappyStream::decompressed_len(&frames, limits).unwrap(),
        data.len()
    );
    assert_eq!(
        SnappyStream::decompress(&frames, limits)
            .unwrap()
            .as_bytes(),
        data
    );
});
