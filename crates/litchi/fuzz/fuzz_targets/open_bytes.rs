#![no_main]

//! Format detection, `open_bytes` and the shared read surface for every
//! format the facade opens.

use libfuzzer_sys::fuzz_target;

#[path = "unified/mod.rs"]
mod unified;

fuzz_target!(|data: &[u8]| {
    if data.len() > unified::MAX_INPUT {
        return;
    }
    let _ = litchi::common::detection::detect_file_format_from_bytes(
        data,
        &litchi::common::detection::SourceLimits::default(),
    );
    if let Ok(file) = litchi::open_bytes(data) {
        let _ = file.format();
        unified::read(&file);
    }
});
