//! Recalculation after edits to BIFF8 formula inputs.
use litchi_xls::cell_values::{FormulaCache, Reference, Value};
use litchi_xls::{Builder, Package};

fn at(column: u32) -> Reference {
    Reference::new(0, column).unwrap()
}

fn workbook() -> Package {
    let mut builder = Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.add_worksheet("Totals").unwrap();
    builder.write_number(data, 0, 0, 3.).unwrap();
    builder.write_number(data, 0, 1, 4.).unwrap();
    let mut names = builder.build().unwrap().edit_sheet_features().unwrap();
    names.add_defined_name("Rate", "Data!$A$1", None).unwrap();
    let package = names.commit().unwrap().into_package();
    let formulas = [
        ("A1*2", FormulaCache::Number(6.)),
        ("SUM(C1:C5)", FormulaCache::Number(6.)),
        ("B1*2", FormulaCache::Number(8.)),
        ("Rate+1", FormulaCache::Number(4.)),
        ("F1&\"!\"", FormulaCache::String("4!".into())),
        ("M1+1", FormulaCache::Number(1.)),
        ("RAND()", FormulaCache::Number(0.25)),
        ("I1+1", FormulaCache::Number(1.25)),
        ("ROW(A1)+COLUMNS(A1:B1)", FormulaCache::Number(3.)),
    ];
    let mut edit = package.edit().unwrap();
    for (i, (formula, _)) in formulas.iter().enumerate() {
        edit.insert_formula("Data", at(2 + i as u32), formula)
            .unwrap();
    }
    edit.insert_formula("Totals", at(0), "Data!D1+1").unwrap();
    let package = edit.commit().unwrap().into_package();
    let mut refresh = package.edit().unwrap();
    for (i, (_, result)) in formulas.into_iter().enumerate() {
        refresh
            .set_value("Data", at(2 + i as u32), Value::FormulaCache(result))
            .unwrap();
    }
    refresh
        .set_value(
            "Totals",
            at(0),
            Value::FormulaCache(FormulaCache::Number(7.)),
        )
        .unwrap();
    refresh.commit().unwrap().into_package()
}

fn cache(book: &Package, sheet: &str, column: u32) -> FormulaCache {
    let cells = book.cell_values().unwrap();
    let sheet = cells.worksheet(sheet.into()).unwrap().unwrap();
    let Value::FormulaCache(value) = sheet.cell(at(column)).unwrap().unwrap().value() else {
        panic!("expected a formula in column {column}");
    };
    value.clone()
}

#[test]
fn input_changes_reach_ranges_names_and_other_sheets_and_undo_exactly() {
    let source = workbook();
    let original = source.to_bytes().unwrap();
    for action in ["write", "clear", "remove"] {
        let mut edit = source.edit().unwrap();
        match action {
            "write" => edit.set_value("Data", at(0), Value::Number(100.)),
            "clear" => edit.set_value("Data", at(0), Value::Blank),
            _ => edit.remove_cell("Data", at(0)),
        }
        .unwrap();
        let (changed, patch) = edit.commit().unwrap().into_parts();
        for column in [2, 3, 5, 6, 8, 9] {
            assert_eq!(
                cache(&changed, "Data", column),
                FormulaCache::Empty,
                "{action} {column}"
            );
        }
        assert_eq!(cache(&changed, "Totals", 0), FormulaCache::Empty);
        for column in [4, 7, 10] {
            assert_eq!(
                cache(&changed, "Data", column),
                cache(&source, "Data", column)
            );
        }
        let undone = changed.apply_semantic(patch.inverse().semantic()).unwrap();
        assert_eq!(undone.package().to_bytes().unwrap(), original);
        assert_eq!(
            changed
                .apply(&patch.inverse())
                .unwrap()
                .package()
                .to_bytes()
                .unwrap(),
            original
        );
    }
}

#[test]
fn added_input_and_equal_writes() {
    let source = workbook();
    let mut edit = source.edit().unwrap();
    edit.set_value("Data", at(0), Value::Number(3.)).unwrap();
    assert_eq!(
        edit.commit().unwrap().package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
    let mut edit = source.edit().unwrap();
    edit.insert_cell("Data", at(12), Value::Number(7.)).unwrap();
    let (changed, _) = edit.commit().unwrap().into_parts();
    assert_eq!(cache(&changed, "Data", 7), FormulaCache::Empty);
    assert_eq!(
        cache(&changed, "Data", 6),
        FormulaCache::String("4!".into())
    );
}

#[test]
fn changing_a_name_expires_its_readers_including_string_results() {
    let source = workbook();
    let mut edit = source.edit_sheet_features().unwrap();
    edit.set_defined_name(1, None, Some("Data!$B$1")).unwrap();
    let changed = edit.commit().unwrap().into_package();
    for column in [5, 6] {
        assert_eq!(cache(&changed, "Data", column), FormulaCache::Empty);
    }
    assert_eq!(cache(&changed, "Data", 2), FormulaCache::Number(6.));
    assert_eq!(cache(&changed, "Totals", 0), FormulaCache::Number(7.));
}

#[test]
fn shared_members_use_their_own_relative_inputs() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/spreadsheet/SharedFormulaTest.xls"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_value(0, Reference::new(4, 129).unwrap(), Value::Number(100.))
        .unwrap();
    let changed = edit.commit().unwrap().into_package();
    let sheet = changed.reader_ref().unwrap().xls_worksheet(0).unwrap();
    for row in [3, 4, 5] {
        let cell = sheet.get_cell(row, 128).unwrap();
        assert_eq!(
            cell.formula_metadata().unwrap().always_calculate(),
            row == 4
        );
        assert!(cell.formula_metadata().unwrap().shared_formula());
    }
}

#[test]
fn changes_inside_a_sheet_span_affect_only_the_intersecting_range() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/ole/xls/FormulaSheetRange.xls"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_value(
        "Sheet3",
        Reference::new(10, 0).unwrap(),
        Value::Number(100.),
    )
    .unwrap();
    let changed = edit.commit().unwrap().into_package();
    let cells = changed.cell_values().unwrap();
    let sheet = cells.worksheet("test".into()).unwrap().unwrap();
    let result = |row| {
        sheet
            .cell(Reference::new(row, 3).unwrap())
            .unwrap()
            .unwrap()
            .value()
    };
    assert_eq!(result(10), &Value::FormulaCache(FormulaCache::Empty));
    assert_eq!(result(11), &Value::FormulaCache(FormulaCache::Number(60.)));
}

#[test]
fn source_backed_number_edits_clear_results_and_replay_in_both_directions() {
    let original = workbook().to_bytes().unwrap();
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("book.xls");
    std::fs::write(&path, &original).unwrap();
    let book = litchi_xls::SourceBackedWorkbook::open(&path).unwrap();
    for col in [0, 1] {
        let mut edit = book.edit_cells().unwrap();
        edit.set_numeric("Data", at(col), 7.).unwrap();
        let (updated, patch) = edit.commit().unwrap().into_parts();
        let mut bytes = Vec::new();
        updated.write_to(&mut bytes).unwrap();
        let changed = Package::from_bytes(&bytes).unwrap();
        for index in if col == 0 {
            &[2, 3, 5, 6][..]
        } else {
            &[4][..]
        } {
            assert_eq!(cache(&changed, "Data", *index), FormulaCache::Empty);
        }
        let mut restored = Vec::new();
        updated
            .apply_cells(&patch.inverse())
            .unwrap()
            .package()
            .write_to(&mut restored)
            .unwrap();
        assert_eq!(restored, original);
    }
}

#[test]
fn relative_names_use_each_callers_row() {
    let mut builder = Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.add_worksheet("Calc").unwrap();
    builder.write_number(data, 0, 0, 10.).unwrap();
    builder.write_number(data, 1, 0, 20.).unwrap();
    let mut names = builder.build().unwrap().edit_sheet_features().unwrap();
    names
        .add_defined_name("CurrentRate", "Data!$A1", None)
        .unwrap();
    let package = names.commit().unwrap().into_package();
    let mut edit = package.edit().unwrap();
    let second = Reference::new(1, 0).unwrap();
    for cell in [at(0), second] {
        edit.insert_formula("Calc", cell, "CurrentRate+1").unwrap();
    }
    let package = edit.commit().unwrap().into_package();
    let mut refresh = package.edit().unwrap();
    for (cell, value) in [(at(0), 11.), (second, 21.)] {
        refresh
            .set_value(
                "Calc",
                cell,
                Value::FormulaCache(FormulaCache::Number(value)),
            )
            .unwrap();
    }
    let book = refresh.commit().unwrap().into_package();
    let mut edit = book.edit().unwrap();
    edit.set_value("Data", second, Value::Number(100.)).unwrap();
    let changed = edit.commit().unwrap().into_package();
    assert_eq!(cache(&changed, "Calc", 0), FormulaCache::Number(11.));
    let cells = changed.cell_values().unwrap();
    let sheet = cells.worksheet("Calc".into()).unwrap().unwrap();
    assert_eq!(
        sheet.cell(second).unwrap().unwrap().value(),
        &Value::FormulaCache(FormulaCache::Empty)
    );
}

#[test]
fn older_inverse_restores_its_saved_results_and_expires_other_dependents() {
    use litchi_xls::cell_values::SemanticPatch;
    let mut builder = Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.write_number(data, 0, 0, 3.).unwrap();
    builder.write_formula(data, 0, 1, "A1*2").unwrap();
    builder.write_formula(data, 0, 2, "B1+1").unwrap();
    let mut edit = builder.build().unwrap().edit().unwrap();
    for (col, n) in [(1, 6.), (2, 7.)] {
        edit.set_value(
            "Data",
            at(col),
            Value::FormulaCache(FormulaCache::Number(n)),
        )
        .unwrap();
    }
    let mut edit = edit.commit().unwrap().into_package().edit().unwrap();
    edit.set_value("Data", at(0), Value::Number(9.)).unwrap();
    let (updated, patch) = edit.commit().unwrap().into_parts();
    // An earlier producer saved only B1 and left C1 populated.
    let mut wire: serde_json::Value =
        serde_json::from_slice(&patch.semantic().inverse().to_deterministic_json().unwrap())
            .unwrap();
    let field = &mut wire["operations"][0]["forward"]["preconditions"]["formula_results"];
    let encoded = field.as_str().unwrap();
    *field = encoded[..encoded.len() / 2].into();
    let undo = SemanticPatch::from_deterministic_json(&serde_json::to_vec(&wire).unwrap()).unwrap();
    let mut edit = updated.edit().unwrap();
    edit.set_value(
        "Data",
        at(2),
        Value::FormulaCache(FormulaCache::Number(19.)),
    )
    .unwrap();
    let older = edit.commit().unwrap().into_package();
    let restored = older.apply_semantic(&undo).unwrap().into_package();
    assert_eq!(cache(&restored, "Data", 1), FormulaCache::Number(6.));
    assert_eq!(cache(&restored, "Data", 2), FormulaCache::Empty);
}

#[test]
fn saved_clear_and_remove_restore_rk_inputs_and_their_dependents() {
    use litchi_xls::cell_values::SemanticPatch;
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/spreadsheet/SharedFormulaTest.xls"
    ))
    .unwrap();
    for clear in [true, false] {
        let mut edit = source.edit().unwrap();
        if clear {
            edit.set_value(0, at(0), Value::Blank).unwrap();
        } else {
            edit.remove_cell(0, at(0)).unwrap();
        }
        let (edited, patch) = edit.commit().unwrap().into_parts();
        let json = patch.semantic().inverse().to_deterministic_json().unwrap();
        let undo = SemanticPatch::from_deterministic_json(&json).unwrap();
        let reopened = Package::from_bytes(&edited.to_bytes().unwrap()).unwrap();
        let restored = reopened.apply_semantic(&undo).unwrap().into_package();
        assert_eq!(cache(&restored, "0", 1), FormulaCache::Number(2.));
        assert_eq!(
            restored
                .cell_values()
                .unwrap()
                .worksheet(0.into())
                .unwrap()
                .unwrap()
                .cell(at(0))
                .unwrap()
                .unwrap()
                .storage(),
            litchi_xls::cell_values::Storage::Rk
        );
    }
}

#[test]
fn empty_recalculation_marker_is_not_a_saved_string() {
    use litchi_core::sheet::{Cell as _, CellValue};
    let mut edit = workbook().edit().unwrap();
    edit.insert_formula(0, Reference::new(0, 14).unwrap(), "A1*A2*A3")
        .unwrap();
    let changed = edit.commit().unwrap().into_package();
    let formula = changed
        .reader_ref()
        .unwrap()
        .xls_worksheet(0)
        .unwrap()
        .get_cell(0, 14)
        .unwrap();
    assert_eq!(formula.value(), &CellValue::Empty);
    assert_eq!(formula.display_formula(), Some("A1*A2*A3"));
}
