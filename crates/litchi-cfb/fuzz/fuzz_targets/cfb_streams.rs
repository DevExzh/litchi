#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_cfb::{OleFile, OleWriter};
use std::io::Cursor;

fuzz_target!(|data: &[u8]| {
    if data.len() > 8192 {
        return;
    }
    let mut writer = OleWriter::new();
    writer.create_storage(&["Sheets"]).unwrap();
    writer.create_stream(&["Sheets", "Notes"], data).unwrap();
    let mut bytes = Cursor::new(Vec::new());
    writer.write_to(&mut bytes).unwrap();
    bytes.set_position(0);
    let mut reopened = OleFile::open(bytes, Default::default()).unwrap();
    assert_eq!(reopened.open_stream(&["Sheets", "Notes"]).unwrap(), data);
});
