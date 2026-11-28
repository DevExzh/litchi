#![no_main]

use libfuzzer_sys::fuzz_target;

fuzz_target!(|data: &[u8]| {
    // Drives raw bytes through litchi-xlsx's SpreadsheetML reader: package
    // admission, the sheet list, per-sheet rows, merges and annotations.
    if data.len() > 4 << 20 {
        return;
    }
    let Ok(package) = litchi_xlsx::Package::from_bytes(data) else {
        return;
    };
    let _ = package.custom_props();
    let workbook = package.workbook();
    for sheet in workbook.sheets().take(16) {
        let _ = sheet.name();
        let _ = sheet.hyperlinks();
        let _ = sheet.comments();
        let _ = sheet.data_validations();
        let _ = sheet.merges();
        let _ = sheet.tables();
        if let Ok(rows) = sheet.rows() {
            for row in rows.take(512) {
                let _ = row;
            }
        }
    }
    let _ = package.to_bytes();
});
