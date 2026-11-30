//! The object codec supplies the directory metadata of every entry it
//! renders, so a source-adopting rewrite never lets an adopted source value
//! stand in for one of them: an object storage removed and added again is
//! published with the fresh defaults even where the source held other values
//! at its path.

use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
use litchi_ole_common::object::{Limits, OpenOptions, Package, Target, Targets};
use std::io::Cursor;

const STAMP: u64 = 0x01D0_1234_5678_9ABC;

fn write_cfb(build: impl FnOnce(&mut OleWriter)) -> Vec<u8> {
    let mut writer = OleWriter::new();
    build(&mut writer);
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn source() -> Vec<u8> {
    write_cfb(|writer| {
        writer
            .create_stream(&["WordDocument"], &[0x5A; 5000])
            .unwrap();
        writer.create_storage(&["ObjectPool"]).unwrap();
        writer.create_storage(&["ObjectPool", "_42"]).unwrap();
        writer
            .set_storage_clsid(&["ObjectPool", "_42"], [0x42; 16])
            .unwrap();
        writer
            .set_storage_metadata(&["ObjectPool"], 0, STAMP, STAMP)
            .unwrap();
        writer
            .set_storage_metadata(&["ObjectPool", "_42"], 0x7, STAMP, STAMP)
            .unwrap();
        writer
            .create_stream(&["ObjectPool", "_42", "CONTENTS"], b"old object")
            .unwrap();
    })
}

fn fields(ole: &OleFile<Cursor<Vec<u8>>>, parent: &[&str], name: &str) -> (String, u32, u64, u64) {
    let entries = ole.list_directory_entries(parent).unwrap();
    let entry = entries.iter().find(|entry| entry.name == name).unwrap();
    (
        entry.clsid.clone(),
        entry.state_bits,
        entry.creation_time,
        entry.modified_time,
    )
}

#[test]
fn a_re_added_object_storage_inherits_no_adopted_source_identity() {
    let replacement = write_cfb(|writer| {
        writer.create_stream(&["CONTENTS"], b"new object").unwrap();
    });
    let targets = Targets::one(Target::new("object", ["ObjectPool", "_42"]).unwrap());
    let package = Package::open_with_options(
        source(),
        OpenOptions::new()
            .targets(targets)
            .limits(Limits::default()),
    )
    .unwrap();
    let mut editor = package.edit().unwrap();
    let path = vec!["ObjectPool".to_owned(), "_42".to_owned()];
    editor.remove_storage_at(&path).unwrap();
    editor.add_storage_at(&path, replacement).unwrap();
    let commit = editor.commit().unwrap();
    let mut output = Vec::new();
    commit.package().write_to(&mut output).unwrap();

    let mut ole = OleFile::open(Cursor::new(output), OleFileLimits::default()).unwrap();
    assert_eq!(
        ole.open_stream(&["ObjectPool", "_42", "CONTENTS"]).unwrap(),
        b"new object"
    );
    // The re-added storage takes the fresh defaults, not the source's
    // CLSID, state bits or FILETIMEs at the same path.
    assert_eq!(
        fields(&ole, &["ObjectPool"], "_42"),
        (String::new(), 0, 0, 0)
    );
    // The untouched container keeps the values the package captured.
    assert_eq!(
        fields(&ole, &[], "ObjectPool"),
        (String::new(), 0, STAMP, STAMP)
    );
}
