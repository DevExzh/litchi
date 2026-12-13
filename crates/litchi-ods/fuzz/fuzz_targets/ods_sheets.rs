#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_ods::{Package, Sheet};

fuzz_target!(|data: &[u8]| {
    let book = Package::new().unwrap();
    let mut names = book.workbook().unwrap().sheet_names();
    let mut edit = book.edit().unwrap();
    // Each NUL-separated chunk names one sheet; a rejected name ends the run.
    for chunk in data.split(|&byte| byte == 0).take(12) {
        // Sheet::new accepts control characters that commit then rejects;
        // keep them out until the two checks agree.
        let name: String = String::from_utf8_lossy(chunk)
            .chars()
            .filter(|ch| !ch.is_control())
            .take(31)
            .collect();
        if name.is_empty() || names.contains(&name) {
            continue;
        }
        let Ok(sheet) = Sheet::new(&name) else {
            return;
        };
        if edit.append_sheet(&sheet).is_err() {
            return;
        }
        names.push(name);
    }
    let output = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let reopened = Package::from_bytes(&output).unwrap();
    assert_eq!(reopened.workbook().unwrap().sheet_names(), names);
});
