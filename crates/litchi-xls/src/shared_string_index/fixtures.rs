//! Check both bucket coordinates against the string boundaries in Excel files.

use super::*;
use crate::encryption::{WriterEncryption, encrypt_workbook_for_write, prepare_workbook_stream};
use crate::writer::book::{self, Book, Cell, RichText, Sheet, Value};

fn verify_stream(data: &[u8]) {
    let frames = litchi_biff::Records::new(data, Default::default())
        .unwrap()
        .map(|frame| frame.unwrap())
        .take_while(|frame| frame.kind().get() != 10)
        .collect::<Vec<_>>();
    let start = frames
        .iter()
        .position(|f| f.kind().get() == SST_RECORD_TYPE)
        .unwrap();
    let end = frames
        .iter()
        .position(|f| f.kind().get() == EXT_SST_RECORD_TYPE)
        .unwrap();
    let scan = crate::records::scan_shared_string_records(
        &frames[start..end],
        &mut crate::ToleranceReport::default(),
    )
    .unwrap();
    assert_eq!(scan.index(0).unwrap().to_payload(), frames[end].payload());
}

#[test]
fn excel_rich_phonetic_and_continued_strings() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    for (file, password) in [
        ("poi/test-data/spreadsheet/54016.xls", None),
        ("poi/test-data/spreadsheet/41139.xls", None),
        ("poi/test-data/spreadsheet/duprich1.xls", None),
        (
            "microsoft-office/excel/excel-encrypted.xls",
            Some("OfficeFixture42!"),
        ),
        ("poi/test-data/spreadsheet/35897-type4.xls", Some("freedom")),
        ("ole/xls/password.xls", Some("password")),
        (
            "poi/test-data/spreadsheet/xor-encryption-abc.xls",
            Some("abc"),
        ),
    ] {
        let mut ole = litchi_cfb::OleFile::open(
            std::fs::File::open(root.join(file)).unwrap(),
            Default::default(),
        )
        .unwrap();
        let bytes = ole.open_stream(&["Workbook"]).unwrap();
        verify_stream(&prepare_workbook_stream(bytes, password).unwrap());
    }
}

#[test]
fn filepass_moves_the_absolute_bucket_starts() {
    let mut sheet = Sheet::new("Data");
    for row in 0..10 {
        sheet.cells.push(Cell {
            row,
            column: 0,
            xf: 0,
            value: Value::Text(RichText::plain(format!("{row}{}", "x".repeat(1100)))),
            formula: None,
        });
    }
    let written = book::write(&Book {
        sheets: vec![sheet],
        ..Book::default()
    })
    .unwrap();
    let clear = written.package.workbook_stream().unwrap();
    let settings = WriterEncryption {
        password: "test".to_string().into(),
        profile: crate::EncryptionProfile::OfficeBinaryRc4,
    };
    let entropy = crate::EncryptionEntropy::generate().unwrap();
    let encrypted = encrypt_workbook_for_write(clear.to_vec(), &settings, Some(&entropy)).unwrap();
    verify_stream(&prepare_workbook_stream(encrypted, Some("test")).unwrap());
}

#[test]
fn old_litchi_placeholders_are_repaired_only_on_a_real_change() {
    use crate::cell_values::Reference;
    use crate::sheet_features::edit::CellAppearance;

    let bytes = include_bytes!("../../../../test-data/workbook-display/formatted-sheets.xls");
    let package = crate::Package::from_bytes(bytes).unwrap();
    let empty = package.edit_sheet_features().unwrap().commit().unwrap();
    assert!(empty.patch().is_noop());
    assert_eq!(empty.into_package().to_bytes().unwrap(), bytes.as_slice());
    let mut edit = package.edit_sheet_features().unwrap();
    let mut change = CellAppearance::default();
    change.font.italic = Some(true);
    edit.set_cell_appearance(&[(0, Reference::new(2, 1).unwrap())], &change)
        .unwrap();
    let saved = edit.commit().unwrap();
    verify_stream(&saved.package().workbook_stream().unwrap());
    let restored = saved
        .package()
        .apply_sheet_features(&saved.patch().inverse())
        .unwrap();
    assert_eq!(restored.package().to_bytes().unwrap(), bytes.as_slice());
}

#[test]
fn fixed_numbers_leave_the_old_index_for_the_next_edit() {
    use crate::cell_values::{Reference, Value};

    let bytes = include_bytes!("../../../../test-data/workbook-display/formatted-sheets.xls");
    let package = crate::Package::from_bytes(bytes).unwrap();
    let mut edit = package.edit().unwrap();
    for (column, value) in [(1, 5.0), (2, 6.0)] {
        edit.set_value(
            "Summary",
            Reference::new(3, column).unwrap(),
            Value::Number(value),
        )
        .unwrap();
    }
    let saved = edit.commit().unwrap();
    assert!(
        saved
            .package()
            .reader_ref()
            .unwrap()
            .shared_string_index()
            .is_err()
    );
    let restored = saved.package().apply(&saved.patch().inverse()).unwrap();
    assert_eq!(restored.package().to_bytes().unwrap(), bytes.as_slice());

    let mut edit = saved.package().edit().unwrap();
    edit.set_value(
        "Summary",
        Reference::new(2, 1).unwrap(),
        Value::Text("Day".into()),
    )
    .unwrap();
    let saved = edit.commit().unwrap().into_package();
    verify_stream(&saved.workbook_stream().unwrap());
}
