#![no_main]

//! Raw bytes through the OpenDocument spreadsheet reader: package admission,
//! the sheet list and publication. Any input yields a result or a typed error.

use std::hint::black_box;

use libfuzzer_sys::fuzz_target;
use litchi_ods::Package;

fuzz_target!(|data: &[u8]| {
    if data.len() > 1 << 20 {
        return;
    }
    let Ok(package) = Package::from_bytes(data) else {
        return;
    };
    if let Ok(workbook) = package.workbook() {
        black_box(workbook.sheet_names());
        black_box(workbook.sheets().len());
    }
    black_box(package.to_bytes().ok());
});
