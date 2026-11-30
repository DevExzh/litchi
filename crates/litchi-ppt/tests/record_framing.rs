//! A top-level record whose declared length overruns the document stream.

use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
use litchi_ppt::writer::Builder;
use litchi_ppt::{Defect, Package, RecordFramingDefect};
use std::io::Cursor;

/// A one-slide deck whose document stream ends with a `DocumentContainer`
/// header declaring `length` payload bytes the stream does not hold, and
/// the stream offset of that header.
fn deck_with_trailing_header(length: u32) -> (Vec<u8>, u32) {
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    builder.add_textbox(slide, 10, 10, 200, 40, "Kept").unwrap();
    let mut encoded = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut builder, &mut encoded).unwrap();
    let mut ole =
        OleFile::open(Cursor::new(encoded.into_inner()), OleFileLimits::default()).unwrap();
    let mut writer = OleWriter::new();
    let mut offset = 0;
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let mut data = ole.open_stream(&names).unwrap();
        if names == ["PowerPoint Document"] {
            offset = u32::try_from(data.len()).unwrap();
            data.extend_from_slice(&[0x0F, 0x00, 0xE8, 0x03]);
            data.extend_from_slice(&length.to_le_bytes());
        }
        writer.create_stream(&names, &data).unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    (output.into_inner(), offset)
}

#[test]
fn an_overrunning_top_level_record_is_skipped_and_recorded() {
    // Above the 256 MiB record payload limit no limit a caller could raise
    // makes the record readable, so the reader treats it as the overrun it
    // is, as it treats a shorter one.
    for length in [0x7000_0000, 0x1000] {
        let (bytes, offset) = deck_with_trailing_header(length);
        let package = Package::from_bytes(&bytes).unwrap();
        let presentation = package.presentation().unwrap();
        assert_eq!(presentation.slide_count(), 1, "{length:#x}");
        assert!(presentation.text().unwrap().contains("Kept"), "{length:#x}");
        let report = presentation.tolerance_report();
        let framing: Vec<_> = report
            .defects()
            .iter()
            .filter(|entry| matches!(entry.defect, Defect::RecordFraming(_)))
            .collect();
        assert_eq!(framing.len(), 1, "{length:#x}: {report:?}");
        assert_eq!(
            framing[0].defect,
            Defect::RecordFraming(RecordFramingDefect::OverrunningRecord {
                record_type: 0x03E8,
                declared_length: length,
                skipped_bytes: 8,
            })
        );
        assert_eq!(framing[0].context, offset);
    }
}

#[test]
fn a_conforming_deck_records_no_framing_defect() {
    let mut builder = Builder::new();
    builder.add_slide().unwrap();
    let presentation = builder.build().unwrap().presentation().unwrap();
    assert!(presentation.tolerance_report().is_clean());
}
