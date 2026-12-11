#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_rtf::{Package, write::Writer};

fuzz_target!(|data: &[u8]| {
    if data.len() > 4096 {
        return;
    }
    let mut bytes = Vec::new();
    let mut writer = Writer::new(&mut bytes);
    writer.write_document_header().unwrap();
    writer.write_str(" ").unwrap();
    writer.write_text(&String::from_utf8_lossy(data)).unwrap();
    writer.write_str("}").unwrap();
    writer.flush().unwrap();
    let reopened = Package::from_bytes(&bytes).unwrap();
    std::hint::black_box(reopened.text());
});
