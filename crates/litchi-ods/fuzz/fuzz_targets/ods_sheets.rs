#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_ods::{Package, Sheet};

fuzz_target!(|data: &[u8]| {
    let mut book = Package::new().unwrap();
    let mut names = book.workbook().unwrap().sheet_names();
    for (i, byte) in data.iter().take(8).enumerate() {
        let name = format!("Tab{i}_{byte}");
        book.append_sheet(&Sheet::new(&name).unwrap()).unwrap();
        names.push(name);
    }
    let output = book.to_bytes().unwrap();
    let reopened = Package::from_bytes(&output).unwrap();
    assert_eq!(reopened.workbook().unwrap().sheet_names(), names);
});
