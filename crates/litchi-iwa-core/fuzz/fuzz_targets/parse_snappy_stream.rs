#![no_main]

//! Raw bytes through the IWA snappy framing and the archive reader behind
//! it. Any input yields a result or a typed error.

use std::hint::black_box;

use libfuzzer_sys::fuzz_target;
use litchi_iwa_core::{Archive, SnappyLimits, SnappyStream};

fuzz_target!(|data: &[u8]| {
    if data.len() > 64 << 10 {
        return;
    }
    let limits = SnappyLimits::new(64 << 10, 256 << 10).unwrap();
    black_box(SnappyStream::decompressed_len(data, limits).ok());
    if let Ok(stream) = SnappyStream::decompress(data, limits) {
        black_box(Archive::parse(stream.as_bytes(), Default::default()).is_ok());
    }
    black_box(Archive::parse(data, Default::default()).is_ok());
});
