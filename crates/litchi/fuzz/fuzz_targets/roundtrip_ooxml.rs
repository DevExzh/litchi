#![no_main]

//! Read -> edit -> save -> reopen through the unified API for DOCX, XLSX, XLSB and PPTX.

use libfuzzer_sys::fuzz_target;
use litchi::FileFormat;

#[path = "unified/mod.rs"]
mod unified;

const FORMATS: &[FileFormat] = &[FileFormat::Docx, FileFormat::Xlsx, FileFormat::Xlsb, FileFormat::Pptx];

fuzz_target!(|data: &[u8]| {
    if data.len() > unified::MAX_INPUT {
        return;
    }
    if let Ok(file) = litchi::open_bytes(data) {
        unified::round_trip(&file, FORMATS);
    }
});
