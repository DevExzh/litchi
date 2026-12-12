#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_cfb::{OleError, OleFile, OleFileLimits, OleWriter};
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
    let data_len = bytes.get_ref().len() as u64;
    let under = OleFileLimits::new(data_len - 1).unwrap();
    assert!(matches!(OleFile::open(Cursor::new(bytes.get_ref()), under),
        Err(OleError::LimitExceeded { observed, maximum, .. }) if observed == data_len && maximum == data_len - 1));
    bytes.set_position(0);
    let mut reopened = OleFile::open(bytes, OleFileLimits::new(data_len).unwrap()).unwrap();
    assert_eq!(reopened.open_stream(&["Sheets", "Notes"]).unwrap(), data);
});
