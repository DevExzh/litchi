#![no_main]

//! Raw bytes through the OpenDocument presentation reader: package
//! admission, the slides and publication. Any input yields a result or a
//! typed error.

use std::hint::black_box;

use libfuzzer_sys::fuzz_target;
use litchi_odp::Package;

fuzz_target!(|data: &[u8]| {
    if data.len() > 1 << 20 {
        return;
    }
    let Ok(package) = Package::from_bytes(data) else {
        return;
    };
    black_box(package.slides().map(|slides| slides.len()).ok());
    black_box(package.to_bytes().ok());
});
