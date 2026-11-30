//! A top-level record whose declared length overruns the document stream.

use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
use litchi_ppt::Package;
use litchi_ppt::writer::Builder;
use std::io::Cursor;

/// A one-slide deck whose document stream ends with a record header that
/// declares `length` payload bytes the stream does not hold.
fn deck_with_trailing_header(length: u32) -> Vec<u8> {
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    builder.add_textbox(slide, 10, 10, 200, 40, "Kept").unwrap();
    let mut encoded = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut builder, &mut encoded).unwrap();
    let mut ole =
        OleFile::open(Cursor::new(encoded.into_inner()), OleFileLimits::default()).unwrap();
    let mut writer = OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let mut data = ole.open_stream(&names).unwrap();
        if names == ["PowerPoint Document"] {
            data.extend_from_slice(&[0x0F, 0x00, 0xE8, 0x03]);
            data.extend_from_slice(&length.to_le_bytes());
        }
        writer.create_stream(&names, &data).unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

#[test]
fn a_length_beyond_the_stream_and_the_payload_limit_is_framing_not_a_limit() {
    // Above the 256 MiB record payload limit: no limit a caller could raise
    // makes the record readable, so the reader treats it as the overrun it
    // is, as it treats a shorter one.
    for length in [0x7000_0000, 0x1000] {
        let package = Package::from_bytes(&deck_with_trailing_header(length)).unwrap();
        let presentation = package.presentation().unwrap();
        assert_eq!(presentation.slide_count(), 1, "{length:#x}");
        assert!(presentation.text().unwrap().contains("Kept"), "{length:#x}");
    }
}
