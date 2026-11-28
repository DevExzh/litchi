#![no_main]

use libfuzzer_sys::fuzz_target;

fuzz_target!(|data: &[u8]| {
    // Drives raw bytes through litchi-xls's BIFF workbook reader: the sheet
    // catalog, per-sheet metadata, the cell-values view and publication.
    if data.len() > 4 << 20 {
        return;
    }
    let Ok(package) = litchi_xls::Package::from_bytes(data) else {
        return;
    };
    let _ = package.metadata();
    let workbook = package.workbook();
    let _ = workbook.sheet_count();
    if let Ok(catalog) = workbook.sheet_catalog() {
        for position in 0..catalog.len().min(16) {
            let _ = workbook.sheet(position);
        }
    }
    let _ = package.cell_values();
    let _ = package.to_bytes();
});
