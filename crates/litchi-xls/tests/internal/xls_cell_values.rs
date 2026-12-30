//! Real-workbook coverage for the bounded BIFF8 `Number` edit seam.

use litchi_cfb::OleFile;
use litchi_core::Position;
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xls::cell_values::{Reference, Selector, Snapshot, Storage};
use litchi_xls::raw::Reader;
use std::io::Cursor;
use std::path::{Path, PathBuf};

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/poi/test-data/spreadsheet")
        .join(name)
}

#[test]
fn real_excel_formula_references_shift_reopen_and_invert() {
    let path =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ole/xls/SimpleWithChoose.xls");
    let source = Snapshot::from_bytes(
        std::fs::read(path).expect("read Microsoft Excel fixture"),
        litchi_xls::ole_object::Limits::default(),
    )
    .expect("open Microsoft Excel formula fixture");
    let mut transaction = source.edit();
    transaction
        .insert_rows(Selector::Position(Position::new(0)), 0, 1)
        .expect("stage reference-bearing Formula shift");
    let commit = transaction
        .commit()
        .expect("commit and fully reopen real Formula shift");

    let reopened = Reader::new(Cursor::new(commit.package().bytes()))
        .expect("reopen shifted Microsoft Excel fixture");
    assert_eq!(
        reopened
            .xls_worksheet(0)
            .expect("formula worksheet")
            .get_cell(2, 1)
            .expect("shifted formula cell")
            .formula(),
        Some("=CHOOSE(2,A3,A4,A5)")
    );
    assert_other_streams_equal(source.bytes(), commit.package().bytes());

    let restored = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .expect("semantically invert real Formula shift");
    let restored_reopen = Reader::new(Cursor::new(restored.package().bytes()))
        .expect("reopen semantically restored Microsoft Excel fixture");
    assert_eq!(
        restored_reopen
            .xls_worksheet(0)
            .expect("restored formula worksheet")
            .get_cell(1, 1)
            .expect("restored formula cell")
            .formula(),
        Some("=CHOOSE(2,A2,A3,A4)")
    );

    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.package())
            .expect("apply exact artifact inverse")
            .bytes(),
        source.bytes()
    );
}

#[test]
fn real_mulrk_field_edit_remains_packed() {
    let path =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ole/xls/FormulaSheetRange.xls");
    let source = Snapshot::from_bytes(
        std::fs::read(path).expect("read MulRk fixture"),
        litchi_xls::ole_object::Limits::default(),
    )
    .expect("parse MulRk fixture");
    let (sheet_position, reference) = source
        .worksheets()
        .find_map(|sheet| {
            sheet
                .cells()
                .find(|cell| cell.storage() == Storage::MulRk)
                .map(|cell| (sheet.position(), cell.reference()))
        })
        .expect("fixture contains MulRk");
    let mut edit = source.edit();
    edit.set_value(
        Selector::Position(Position::new(sheet_position)),
        reference,
        litchi_xls::cell_values::Value::Number(123.0),
    )
    .expect("stage exact RK value");
    let commit = edit.commit().expect("commit MulRk field");
    let cell = commit
        .package()
        .worksheet(Selector::Position(Position::new(sheet_position)))
        .expect("resolve sheet")
        .expect("sheet exists")
        .cell(reference)
        .expect("unique cell")
        .expect("cell exists");
    assert_eq!(cell.storage(), Storage::MulRk);
    assert_eq!(cell.value(), &litchi_xls::cell_values::Value::Number(123.0));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.package())
            .expect("inverse MulRk patch")
            .bytes(),
        source.bytes()
    );
}

#[test]
fn real_mulrk_edge_deletion_rebuilds_and_semantically_repacks() {
    let path =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ole/xls/FormulaSheetRange.xls");
    let source = Snapshot::from_bytes(
        std::fs::read(path).expect("read MulRk fixture"),
        litchi_xls::ole_object::Limits::default(),
    )
    .expect("parse MulRk fixture");
    let (sheet_position, reference) = source
        .worksheets()
        .find_map(|sheet| {
            sheet
                .cells()
                .find(|cell| cell.storage() == Storage::MulRk)
                .map(|cell| (sheet.position(), cell.reference()))
        })
        .expect("fixture contains a MulRk edge");
    let mut transaction = source.edit();
    transaction
        .remove_cell(Selector::Position(Position::new(sheet_position)), reference)
        .expect("stage packed edge removal");
    let commit = transaction.commit().expect("remove and reopen packed edge");
    assert!(
        commit
            .package()
            .worksheet(Selector::Position(Position::new(sheet_position)))
            .expect("resolve edited sheet")
            .expect("edited sheet exists")
            .cell(reference)
            .expect("unique removed location")
            .is_none()
    );
    let restored = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .expect("semantically restore packed edge");
    assert_eq!(
        restored
            .package()
            .worksheet(Selector::Position(Position::new(sheet_position)))
            .expect("resolve restored sheet")
            .expect("restored sheet exists")
            .cell(reference)
            .expect("unique restored location")
            .expect("restored packed cell")
            .storage(),
        Storage::MulRk
    );
}

#[test]
fn real_fixture_number_commit_reopens_and_preserves_other_streams() {
    let source = Snapshot::from_bytes(
        std::fs::read(fixture("44010-TwoCharts.xls")).expect("read real XLS fixture"),
        litchi_xls::ole_object::Limits::default(),
    )
    .expect("parse real XLS fixture");
    let (sheet_position, number) = source
        .worksheets()
        .find_map(|worksheet| {
            worksheet
                .numbers()
                .find(|number| number.value().is_finite())
                .map(|number| (worksheet.position(), number))
        })
        .expect("real fixture contains a finite BIFF8 Number record");
    let reference = Reference::new(
        u32::from(number.reference().row()),
        u32::from(number.reference().column()),
    )
    .expect("checked source reference");
    let replacement = if number.value().to_bits() == 12_345.25_f64.to_bits() {
        54_321.5
    } else {
        12_345.25
    };

    let mut edit = source.edit();
    edit.set_number(
        Selector::Position(Position::new(sheet_position)),
        reference,
        replacement,
    )
    .expect("stage Number replacement");
    let commit = edit.commit().expect("publish Number replacement");
    assert_eq!(commit.diagnostics().changed_number_fields(), 1);
    assert_eq!(commit.diagnostics().touched_streams(), 1);
    // G3 feeds H3. Its saved "ECART" result owns a twelve-byte
    // String record, so removing it also relocates both chart sheets.
    assert_eq!(reference, Reference::new(2, 6).unwrap());
    assert_eq!(
        source.workbook_stream().len(),
        commit.package().workbook_stream().len() + 12
    );
    let restored = commit
        .patch()
        .semantic()
        .inverse()
        .apply(commit.package())
        .unwrap();
    assert_eq!(
        restored.package().workbook_stream(),
        source.workbook_stream()
    );

    assert_other_streams_equal(source.bytes(), commit.package().bytes());
    let reopened = Reader::new(Cursor::new(commit.package().bytes()))
        .expect("committed package reopens through the public workbook reader");
    let parsed_index = reopened
        .sheet(sheet_position)
        .and_then(litchi_xls::SheetMetadata::parsed_worksheet_index)
        .expect("edited tab remains a parsed worksheet");
    let dependent = reopened
        .xls_worksheet(parsed_index)
        .unwrap()
        .get_cell(2, 7)
        .unwrap();
    assert_eq!(dependent.value(), &CellValue::String(String::new()));
    assert!(dependent.formula_metadata().unwrap().always_calculate());
    let cell = reopened
        .xls_worksheet(parsed_index)
        .expect("edited worksheet")
        .get_cell(u32::from(reference.row()), u32::from(reference.column()))
        .expect("edited cell");
    let actual = match cell.value() {
        CellValue::Float(value) | CellValue::DateTime(value) => *value,
        value @ (CellValue::Empty
        | CellValue::Bool(_)
        | CellValue::Int(_)
        | CellValue::String(_)
        | CellValue::Error(_)
        | CellValue::Formula { .. }) => {
            panic!("edited Number reopened as unexpected value {value:?}")
        },
    };
    assert_eq!(actual.to_bits(), replacement.to_bits());

    let applied = commit.patch().apply(&source).expect("apply exact source");
    assert_eq!(applied.bytes(), commit.package().bytes());
    assert!(commit.patch().apply(&applied).is_err());
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&applied)
            .expect("apply inverse")
            .bytes(),
        source.bytes()
    );
}

#[test]
fn multiple_real_fixtures_rename_and_fully_reopen() {
    for (name, replacement) in [
        ("44010-TwoCharts.xls", "Chart Data Renamed"),
        ("unicodeNameRecord.xls", "Unicode Renamed"),
    ] {
        let source = Snapshot::from_bytes(
            std::fs::read(fixture(name)).expect("read real fixture"),
            litchi_xls::ole_object::Limits::default(),
        )
        .expect("open real fixture transaction");
        let position = source
            .worksheets()
            .next()
            .expect("fixture has a worksheet")
            .position();
        let mut transaction = source.edit();
        transaction
            .rename_sheet(Selector::Position(Position::new(position)), replacement)
            .expect("stage real-fixture rename");
        let commit = transaction
            .commit()
            .expect("commit and reopen real fixture");
        assert_eq!(
            commit
                .package()
                .worksheet(Selector::Position(Position::new(position)))
                .expect("resolve reopened worksheet")
                .expect("reopened worksheet exists")
                .name(),
            replacement
        );
        assert_other_streams_equal(source.bytes(), commit.package().bytes());
        Reader::new(Cursor::new(commit.package().bytes()))
            .expect("renamed real fixture fully reopens");
    }
}

fn assert_other_streams_equal(before: &[u8], after: &[u8]) {
    let mut source_ole = OleFile::open(Cursor::new(before), litchi_cfb::OleFileLimits::default())
        .expect("source CFB");
    let mut target_ole = OleFile::open(Cursor::new(after), litchi_cfb::OleFileLimits::default())
        .expect("target CFB");
    let before_paths = source_ole.list_streams();
    let after_paths = target_ole.list_streams();
    assert_eq!(before_paths, after_paths);
    for path in before_paths {
        if path.len() == 1 && matches!(path[0].as_str(), "Workbook" | "Book") {
            continue;
        }
        let refs = path.iter().map(String::as_str).collect::<Vec<_>>();
        assert_eq!(
            source_ole.open_stream(&refs).expect("source stream"),
            target_ole.open_stream(&refs).expect("target stream"),
            "stream payload changed at {path:?}"
        );
    }
}
