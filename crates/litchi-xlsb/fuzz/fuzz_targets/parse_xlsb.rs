#![no_main]

use libfuzzer_sys::fuzz_target;

fuzz_target!(|data: &[u8]| {
    // Drives raw bytes through litchi-xlsb's BIFF12 reader: package
    // admission, the sheet catalog, per-sheet cell values and comments.
    if data.len() > 4 << 20 {
        return;
    }
    let Ok(package) = litchi_xlsb::Package::from_bytes(data) else {
        return;
    };
    let Ok(workbook) = package.workbook() else {
        return;
    };
    let sheets = workbook.sheets().len();
    let _ = workbook.theme();
    let _ = workbook.differential_formats();
    for sheet in 0..sheets.min(16) {
        let _ = workbook.cell_values(sheet);
        let _ = workbook.sheet_comments(sheet);
        let _ = workbook.drawing_elements(sheet);
    }
    let _ = package.to_bytes();
});
