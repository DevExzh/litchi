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
