//! An Excel what-if table stores its results in ordinary value records.
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xlsb::cell_values::{Reference, Scalar};
use litchi_xlsb::{Package, Worksheet};

const OWNERS: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");

fn at(cell: &str) -> Reference {
    let (row, col) = litchi_xlsb::formula::Range::parse_a1(cell)
        .unwrap()
        .top_left();
    Reference::new(row, col).unwrap()
}

fn edit_sheet(source: &Package) -> litchi_xlsb::cell_values::Edit {
    source
        .edit_cell_values(0)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap()
}

fn with_readers() -> Package {
    let source = Package::from_bytes(OWNERS).unwrap();
    let mut edit = edit_sheet(&source);
    for (cell, formula, value) in [
        ("R4", "J7&\"!\"", "13!"),
        ("S4", "P7&\"!\"", "165!"),
        ("T4", "R4&S4", "13!165!"),
    ] {
        edit.set_formula_text(at(cell), formula).unwrap();
        edit.set_formula_string_cache(at(cell), value.into())
            .unwrap();
    }
    edit.commit().unwrap().into_package()
}

fn check(sheet: &Worksheet, one: bool, two: bool) {
    for row in 3..=6 {
        for col in [9, 12, 13, 14, 15] {
            let cell = sheet.get_cell(row, col).unwrap();
            assert_eq!(
                matches!(cell.value(), CellValue::Empty),
                if col == 9 { one } else { two },
                "row {row}, column {col}"
            );
        }
    }
    for (col, cleared) in [(17, one), (18, two), (19, one || two), (3, false)] {
        let cell = sheet.get_cell(3, col).unwrap();
        assert!(cell.is_formula());
        assert_eq!(cell.cached_value().is_none(), cleared, "column {col}");
    }
}

#[test]
fn headings_and_the_model_clear_only_their_own_tables_and_readers() {
    let source = with_readers();
    let before = source.to_bytes().unwrap();
    check(
        &source.workbook().unwrap().worksheet(0).unwrap(),
        false,
        false,
    );
    for (cell, one, two) in [
        ("I3", false, false),
        ("I4", true, false),
        ("M3", false, true),
        ("L7", false, true),
        ("H5", true, true),
        ("H6", true, true),
        ("L3", false, true),
        ("B8", false, false),
    ] {
        let mut edit = edit_sheet(&source);
        match cell {
            "H6" => {
                edit.set_formula_text(at(cell), "H4*H5+6").unwrap();
            },
            "L3" => {
                edit.remove(at(cell)).unwrap();
            },
            _ => {
                edit.set_scalar(at(cell), Scalar::Number(42.0)).unwrap();
            },
        }
        let change = edit.commit().unwrap();
        let after = Package::from_bytes(&change.package().to_bytes().unwrap()).unwrap();
        check(&after.workbook().unwrap().worksheet(0).unwrap(), one, two);
        let undo = after.apply_cell_values(&change.patch().inverse()).unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), before);
    }
}

#[test]
fn assigning_a_heading_its_existing_value_preserves_the_whole_file() {
    let source = Package::from_bytes(OWNERS).unwrap();
    let mut edit = edit_sheet(&source);
    assert!(!edit.set_scalar(at("I4"), Scalar::Number(1.0)).unwrap());
    assert_eq!(edit.commit().unwrap().package().to_bytes().unwrap(), OWNERS);
}

#[test]
fn moving_a_heading_formula_that_depends_on_its_row_clears_its_table() {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    use litchi_xlsb::sheet::settings::Line;

    let mut opc =
        OpcPackage::from_bytes(&with_readers().to_bytes().unwrap(), Default::default()).unwrap();
    let sheet = opc
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.bin").unwrap())
        .unwrap();
    let mut data = sheet.blob().to_vec();
    // Point the first heading (J3) at D4, whose formula is ROW()*2.
    // L3 keeps its original H6 reference.
    let operand = [0x44, 5, 0, 0, 0, 7, 0xc0];
    let start = data
        .windows(operand.len())
        .position(|w| w == operand)
        .unwrap();
    data[start + 1] = 3;
    data[start + 5] = 3;
    sheet.set_blob(data);
    let source = Package::from_bytes(&PackageWriter::to_bytes(&opc).unwrap()).unwrap();
    let mut edit = source
        .edit_worksheet_settings_with_options(Default::default())
        .unwrap();
    edit.insert_lines(0, true, 0, &[Line::default()]).unwrap();
    assert!(edit.outdated_results().iter().any(|v| v.cell == (0, 3, 9)));
    let preview = edit.preview().unwrap();
    let sheet = preview.workbook().unwrap().worksheet(0).unwrap();
    assert!(matches!(
        sheet.get_cell(7, 9).unwrap().value(),
        CellValue::Empty
    ));
    assert!(sheet.get_cell(4, 17).unwrap().cached_value().is_none());
    assert!(sheet.get_cell(4, 18).unwrap().cached_value().is_some());
}
