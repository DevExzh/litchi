//! The workbook result includes all dependent worksheet streams.

use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait};
use litchi_xlsb::{
    Package,
    cell_values::{Reference, Scalar},
};

#[test]
fn changing_a_price_marks_the_product_total_and_link_on_another_sheet() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
    ))
    .unwrap();
    let bytes = source.to_bytes().unwrap();
    let at = Reference::new(1, 2).unwrap();
    let mut edit = source
        .edit_cell_values("Sheet1")
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    assert!(!edit.set_scalar(at, Scalar::Number(1.25)).unwrap());
    assert_eq!(edit.commit().unwrap().package().to_bytes().unwrap(), bytes);
    for remove in [false, true] {
        let mut edit = source
            .edit_cell_values("Sheet1")
            .unwrap()
            .resolve()
            .unwrap()
            .unwrap();
        if remove {
            assert!(edit.remove(at).unwrap());
        } else {
            assert!(edit.set_scalar(at, Scalar::Number(12.0)).unwrap());
        }
        let commit = edit.commit().unwrap();
        let after = commit.package();
        let book = after.workbook().unwrap();
        assert!(book.calc().has(litchi_xlsb::calc::Opts::FULL_ON_LOAD));
        for (name, row, col) in [("Sheet1", 1, 3), ("Sheet1", 5, 3), ("Sheet2", 2, 1)] {
            let ws = book.worksheet_by_name(name).unwrap();
            let c = ws.get_cell(row, col).unwrap();
            assert!(c.is_formula());
            assert_eq!(c.formula_flags().unwrap() & 2, 2);
            assert_eq!(c.cached_value(), None);
        }
        let sheet = book.worksheet_by_name("Sheet1").unwrap();
        assert_eq!(
            sheet.get_cell(2, 3).unwrap().cached_value(),
            Some(&CellValue::Float(12.5))
        );
        let linked = book.worksheet_by_name("Sheet2").unwrap();
        assert_eq!(
            linked.get_cell(3, 1).unwrap().cached_value(),
            Some(&CellValue::Float(14.0))
        );
        let undo = after.apply_cell_values(&commit.patch().inverse()).unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), bytes);
    }
}

#[test]
fn first_insertion_after_removing_the_last_cell_starts_a_new_used_range() {
    let source =
        Package::from_bytes(include_bytes!("../../../test-data/ooxml/xlsb/Simple.xlsb")).unwrap();
    let a = Reference::new(0, 0).unwrap();
    let b = Reference::new(1, 1).unwrap();
    let insert = |book: &Package, grouped| {
        let mut edit = book
            .edit_cell_values(0usize)
            .unwrap()
            .resolve()
            .unwrap()
            .unwrap();
        if grouped {
            edit.remove(a).unwrap();
        }
        edit.set_scalar(b, Scalar::Number(55.0)).unwrap();
        edit.commit().unwrap().into_package().to_bytes().unwrap()
    };
    let mut edit = source
        .edit_cell_values(0usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    edit.remove(a).unwrap();
    let removed = edit.commit().unwrap();
    assert_eq!(insert(&source, true), insert(removed.package(), false));
}

#[test]
fn collecting_ordinary_inputs_does_not_reload_the_worksheet() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
    ))
    .unwrap();
    let mut edit = source
        .edit_cell_values("Sheet1")
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    edit.set_scalar(Reference::new(0, 701).unwrap(), Scalar::Number(7.0))
        .unwrap();
    let commit = edit.commit().unwrap();
    let book = commit.package().workbook().unwrap();
    // Validation loads the edited worksheet once. A second lookup is a
    // full parse when the worksheet exceeds the retention budget.
    let stats = book.semantic_cache_diagnostics();
    assert_eq!((stats.hits, stats.builds), (0, 1), "{stats:?}");
    let sheet = book.worksheet_by_name("Sheet1").unwrap();
    assert!(sheet.get_cell(1, 3).unwrap().cached_value().is_some());
}

fn grouped_results(array: bool) -> Package {
    use litchi_xlsb::{
        builder::{Builder, Worksheet},
        formula::ParsedFormula,
    };
    let mut sheet = Worksheet::new("Data");
    for row in 0..2u32 {
        sheet.set_cell(row, 0, 2.0);
        sheet.set_cell(row, 1, 4.0);
        let mut rgce = vec![0x44];
        rgce.extend(row.to_le_bytes());
        rgce.extend(1u16.to_le_bytes());
        sheet.set_cell_formula_binary(
            row,
            2,
            4.0.into(),
            ParsedFormula {
                rgce,
                rgcb: Vec::new(),
            },
            false,
            0,
        );
    }
    if array {
        sheet.set_array_formula(0, 1, 1, 1, "A1:A2*2").unwrap();
    } else {
        sheet.set_shared_formula(0, 1, 1, 1, "A1*2").unwrap();
    }
    let mut builder = Builder::new();
    builder.add_worksheet(sheet);
    builder.build().unwrap()
}

#[test]
fn changing_an_array_definition_clears_all_results_and_their_readers() {
    let source = grouped_results(true);
    let mut edit = source.edit_cell_values(0).unwrap();
    edit.replace_array_formula(Reference::new(1, 1).unwrap(), "A1:A2*3")
        .unwrap();
    let commit = edit.commit().unwrap();
    let book = commit.package().workbook().unwrap();
    let sheet = book.worksheet_by_name("Data").unwrap();
    for row in 0..2 {
        for col in [1, 2] {
            let cell = sheet.get_cell(row, col).unwrap();
            assert!(cell.is_formula());
            assert_eq!(cell.cached_value(), None, "{row} {col}");
        }
    }
    let restored = commit
        .package()
        .apply_cell_values(&commit.patch().inverse())
        .unwrap();
    assert_eq!(
        restored.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn expanding_a_shared_follower_preserves_its_readers() {
    let source = grouped_results(false);
    let mut edit = source.edit_cell_values(0).unwrap();
    edit.set_formula_text(Reference::new(0, 1).unwrap(), "A1*9")
        .unwrap();
    let commit = edit.commit().unwrap();
    let book = commit.package().workbook().unwrap();
    let sheet = book.worksheet_by_name("Data").unwrap();
    assert_eq!(sheet.get_cell(0, 2).unwrap().cached_value(), None);
    for col in [1, 2] {
        assert_eq!(
            sheet.get_cell(1, col).unwrap().cached_value(),
            Some(&CellValue::Float(4.0))
        );
    }
}

#[test]
fn an_expanded_shared_member_still_tracks_edits_in_the_same_transaction() {
    for replace in [false, true] {
        let source = grouped_results(false);
        let mut edit = source.edit_cell_values(0).unwrap();
        edit.set_scalar(Reference::new(0, 1).unwrap(), Scalar::Number(5.0))
            .unwrap();
        if replace {
            edit.set_formula_text(Reference::new(1, 1).unwrap(), "A2*3")
                .unwrap();
        } else {
            edit.set_scalar(Reference::new(1, 0).unwrap(), Scalar::Number(9.0))
                .unwrap();
        }
        let commit = edit.commit().unwrap();
        let book = commit.package().workbook().unwrap();
        let sheet = book.worksheet_by_name("Data").unwrap();
        for col in [1, 2] {
            assert_eq!(sheet.get_cell(1, col).unwrap().cached_value(), None);
        }
    }
}

#[test]
fn qualified_local_name_keeps_its_result_until_the_source_changes() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    use litchi_xlsb::named_ranges::Definition;

    let mut book = Builder::new();
    let mut data = Worksheet::new("Data");
    data.set_cell(0, 0, 42.0);
    book.add_worksheet(data);
    book.add_named_range(
        Definition::new("Sales".into(), Some(0)).with_formula(vec![0x3a, 2, 0, 0, 0, 0, 0, 0, 0]),
    );
    let mut calc = Worksheet::new("Calc");
    calc.set_cell_formula_binary(
        0,
        0,
        CellValue::Float(42.0),
        litchi_xlsb::ParsedFormula {
            rgce: vec![0x59, 0, 0, 1, 0, 0, 0],
            rgcb: Vec::new(),
        },
        false,
        0,
    );
    book.add_worksheet(calc);
    let source = book.build().unwrap();
    for (row, col, expected) in [(98, 25, Some(CellValue::Float(42.0))), (0, 0, None)] {
        let mut edit = source
            .edit_cell_values("Data")
            .unwrap()
            .resolve()
            .unwrap()
            .unwrap();
        edit.set_scalar(Reference::new(row, col).unwrap(), Scalar::Number(1.0))
            .unwrap();
        let commit = edit.commit().unwrap();
        let book = commit.package().workbook().unwrap();
        let sheet = book.worksheet_by_name("Calc").unwrap();
        assert_eq!(
            sheet.get_cell(0, 0).unwrap().cached_value(),
            expected.as_ref()
        );
        let restored = commit
            .package()
            .apply_cell_values(&commit.patch().inverse())
            .unwrap();
        assert_eq!(
            restored.package().to_bytes().unwrap(),
            source.to_bytes().unwrap()
        );
    }
}
