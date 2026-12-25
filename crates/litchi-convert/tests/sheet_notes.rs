//! Notes keep their text, place and visibility between the workbook formats.
//! Excel shows a note only when the sheet also names a box for it.

use litchi_convert::{Options, convert};
use litchi_core::FileFormat;
use litchi_xlsx::authoring::{NoteBox, note_boxes};
use std::path::Path;

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name),
    )
    .unwrap()
}

/// The boxes of each worksheet of an XLSX or XLSB package, in part order.
fn boxes(bytes: &[u8]) -> Vec<Vec<NoteBox>> {
    let package = litchi_opc::OpcPackage::from_vec(bytes.to_vec(), Default::default()).unwrap();
    let mut names: Vec<_> = package
        .iter_parts()
        .map(|part| part.partname().clone())
        .filter(|name| {
            name.as_str().starts_with("/xl/worksheets/sheet")
                && !name.as_str().contains("binaryIndex")
        })
        .collect();
    names.sort_by_key(|name| name.to_string());
    names
        .iter()
        .map(|name| note_boxes(&package, name))
        .collect()
}

fn to(bytes: &[u8], format: FileFormat) -> Vec<u8> {
    convert(bytes, format, &Options::new()).unwrap().output
}

#[test]
fn xlsx_and_xlsb_keep_the_box_of_every_note() {
    for name in [
        "ooxml/xlsx/SimpleWithComments.xlsx",
        "poi/test-data/spreadsheet/right-to-left.xlsx",
        "ooxml/xlsb/comments.xlsb",
        "poi/test-data/spreadsheet/testVarious.xlsb",
    ] {
        let source = fixture(name);
        let mut expected = boxes(&source);
        assert!(expected.iter().any(|sheet| !sheet.is_empty()), "{name}");
        for sheet in &mut expected {
            sheet.sort_by_key(|note| (note.row, note.column));
        }
        for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
            if name.ends_with("xlsx") == (format == FileFormat::Xlsx) {
                continue;
            }
            let converted = to(&source, format);
            let mut found = boxes(&converted);
            for sheet in &mut found {
                sheet.sort_by_key(|note| (note.row, note.column));
            }
            assert_eq!(found, expected, "{name} to {format:?}");
        }
    }
}

#[test]
fn xls_keeps_which_notes_are_shown() {
    let shown = |notes: Vec<litchi_xls::sheet_features::Note>| -> Vec<_> {
        notes
            .into_iter()
            .map(|note| (u32::from(note.row), u32::from(note.column), note.visible))
            .collect()
    };
    let source = fixture("ooxml/xlsx/SimpleWithComments.xlsx");
    let mut expected: Vec<_> = boxes(&source)[0]
        .iter()
        .map(|note| (note.row, note.column, note.visible))
        .collect();
    expected.sort_unstable();
    assert!(expected.iter().any(|note| note.2) && expected.iter().any(|note| !note.2));
    let xls = to(&source, FileFormat::Xls);
    let package = litchi_xls::Package::from_bytes(&xls).unwrap();
    let notes = package
        .sheet_features(0, litchi_xls::sheet_features::FeatureSet::NOTES)
        .unwrap()
        .notes;
    let mut found = shown(notes);
    found.sort_unstable();
    assert_eq!(found, expected);
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let mut found: Vec<_> = boxes(&to(&xls, format))[0]
            .iter()
            .map(|note| (note.row, note.column, note.visible))
            .collect();
        found.sort_unstable();
        assert_eq!(found, expected, "{format:?}");
    }
}
