//! Object rewrites of compound files whose directory entries carry fields
//! that belong to the other entry kind: a CLSID on a stream, an allocation
//! on a storage. Real producers leave such residue; readers ignore it, and a
//! rewrite publishes the all-zero values [MS-CFB] 2.6.1 requires.

use litchi_cfb::{DirectoryDefect, OleFile, OleFileLimits, OleWriter};
use litchi_ole_common::object::Package;
use std::io::Cursor;

fn source() -> Vec<u8> {
    let mut writer = OleWriter::new();
    writer
        .create_stream(&["WordDocument"], &[0x5A; 5000])
        .unwrap();
    writer.create_storage(&["ObjectPool"]).unwrap();
    writer
        .create_stream(&["ObjectPool", "_1", "Contents"], b"object")
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

/// The byte offset of the directory entry named `name`.
fn entry_offset(bytes: &[u8], name: &str) -> usize {
    let mut encoded: Vec<u8> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
    encoded.extend([0, 0]);
    let length = u16::try_from(encoded.len()).unwrap().to_le_bytes();
    (512..bytes.len() - 128)
        .step_by(128)
        .find(|&offset| {
            bytes[offset..].starts_with(&encoded) && bytes[offset + 64..offset + 66] == length
        })
        .unwrap_or_else(|| panic!("no directory entry named {name}"))
}

fn with_residue() -> Vec<u8> {
    let mut bytes = source();
    let stream = entry_offset(&bytes, "WordDocument");
    bytes[stream + 80..stream + 96].fill(0xA5);
    let storage = entry_offset(&bytes, "ObjectPool");
    bytes[storage + 116..storage + 120].copy_from_slice(&0xFFFF_FFFFu32.to_le_bytes());
    bytes[storage + 120..storage + 124].copy_from_slice(&77u32.to_le_bytes());
    bytes
}

#[test]
fn the_reader_records_the_residue_and_reads_zero_values() {
    let file = OleFile::open(Cursor::new(with_residue()), OleFileLimits::default()).unwrap();
    let report = file.tolerance_report();
    assert!(report.contains(DirectoryDefect::StreamClassId));
    assert!(report.contains(DirectoryDefect::StorageAllocationFields));
}

#[test]
fn a_package_with_directory_residue_opens_and_its_no_op_output_is_the_source() {
    let bytes = with_residue();
    let package = Package::open(bytes.clone()).expect("residue is not a refusal");
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    assert_eq!(output, bytes);
}

#[test]
fn a_stream_edit_publishes_the_required_zero_fields() {
    let bytes = with_residue();
    let package = Package::open(bytes.clone()).unwrap();
    let mut edit = package.edit().unwrap();
    edit.put_stream(&["WordDocument".to_owned()], vec![0x33; 6000])
        .expect("residue does not block a rewrite");
    let commit = edit.commit().unwrap();
    let mut output = Vec::new();
    commit.package().write_to(&mut output).unwrap();

    let mut file = OleFile::open(Cursor::new(output), OleFileLimits::default()).unwrap();
    assert!(
        file.tolerance_report().is_clean(),
        "{:?}",
        file.tolerance_report().defects()
    );
    assert_eq!(file.open_stream(&["WordDocument"]).unwrap(), [0x33; 6000]);
    assert_eq!(
        file.open_stream(&["ObjectPool", "_1", "Contents"]).unwrap(),
        b"object"
    );
}
