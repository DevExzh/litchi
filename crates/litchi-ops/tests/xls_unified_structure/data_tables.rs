//! Excel's one-input and two-input what-if tables share the model in H6.
use super::*;
use cell_moves::{caches, shift};
use litchi_ops::{
    Key, Props,
    batch::{Options, Unsupported},
};

const BOOK: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xls");

#[test]
fn table_results_follow_their_own_edges_and_model() {
    for eager in [true, false] {
        let file = open_owner(BOOK, eager);
        let same = file
            .set("/Sheet1/L3", props! {Key::wire("formula")=>"H6"})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), BOOK);
        let same = file
            .set("/Sheet1/I4", props! {Key::wire("value")=>1})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), BOOK);
        for (address, cleared, kept) in [("I4", "J4", "M4"), ("L4", "P4", "M5"), ("N3", "N7", "M4")]
        {
            let step = file
                .set(
                    format!("/Sheet1/{address}").as_str(),
                    props! {Key::wire("value")=>99},
                )
                .unwrap();
            let changed = reopen(&step);
            assert_eq!(text(&changed, &format!("/Sheet1/{cleared}")), "");
            assert_eq!(
                text(&changed, &format!("/Sheet1/{kept}")),
                text(&file, &format!("/Sheet1/{kept}"))
            );
        }
        let step = file
            .set("/Sheet1/H4", props! {Key::wire("value")=>99})
            .unwrap();
        caches(
            &reopen(&step),
            &["/Sheet1/H6", "/Sheet1/J3", "/Sheet1/L3"],
            &[
                ("/Sheet1/C4", "20"),
                ("/Sheet1/J7", "13"),
                ("/Sheet1/M4", "15"),
                ("/Sheet1/P7", "165"),
            ],
        );
        let step = file
            .set("/Sheet1/L3", props! {Key::wire("formula")=>"H6+1"})
            .unwrap();
        caches(
            &reopen(&step),
            &["/Sheet1/M4", "/Sheet1/P7"],
            &[("/Sheet1/J7", "13")],
        );
    }
}

#[test]
fn shifted_table_moves_as_one_and_keeps_its_inputs() {
    let source = open_owner(BOOK, true);
    let movement = shift("/Sheet1/L2:P2", "down");
    let input = shift("/Sheet1/H3", "down");
    let moved = source.apply(movement.clone()).unwrap();
    let step = moved.file().apply(input.clone()).unwrap();
    let bytes = step.file().to_bytes().unwrap();
    let reader = litchi_xls::raw::Reader::new(std::io::Cursor::new(&bytes)).unwrap();
    let table = reader.xls_worksheet(0).unwrap().data_tables()[1];
    assert_eq!(
        table.range(),
        litchi_xls::DataTableRange::new(4, 7, 12, 15).unwrap()
    );
    use litchi_xls::{DataTableInputCell::Present, DataTableKind};
    assert_eq!(
        table.kind(),
        &DataTableKind::TwoVariable {
            row_input: Present { row: 5, col: 7 },
            column_input: Present { row: 4, col: 7 }
        }
    );
    caches(
        step.file(),
        &[],
        &[
            ("/Sheet1/M5", "15"),
            ("/Sheet1/P8", "165"),
            ("/Sheet1/J7", "13"),
        ],
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = source
            .batch([movement.clone(), input.clone()], mode)
            .unwrap();
        assert_eq!(batch.file().to_bytes().unwrap(), bytes);
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            BOOK
        );
    }
}

#[test]
fn a_cut_names_the_table_and_warn_keeps_the_other_key() {
    let source = open_owner(BOOK, true);
    let item = shift("/Sheet1/M2", "down");
    let err = source.apply(item.clone()).unwrap_err();
    assert_eq!(err.property_wire(), Some("Shift"));
    assert!(err.to_string().contains("data table"), "{err}");
    let warn = Options::new().unsupported(Unsupported::Warn);
    for reverse in [true, false] {
        let mut item = item.clone();
        item.props = Some(if reverse {
            Props::new()
                .with(Key::wire("value"), "kept")
                .with(Key::wire("Shift"), "down")
        } else {
            Props::new()
                .with(Key::wire("Shift"), "down")
                .with(Key::wire("value"), "kept")
        });
        let changed = source.apply_with(item.clone(), &warn).unwrap();
        assert_eq!(changed.value().warnings[0].property_wire(), Some("Shift"));
        assert_eq!(text(changed.file(), "/Sheet1/M2"), "kept");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = source.batch_with([item.clone()], &warn.mode(mode)).unwrap();
            assert_eq!(
                batch.file().to_bytes().unwrap(),
                changed.file().to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn translated_inputs_change_formula_text_without_changing_table_values() {
    use litchi_xls::{
        Package,
        cell_values::{FormulaCache, Reference, Selector, Value},
    };
    let sheet = Selector::Name("Sheet1");
    let source = Package::from_bytes(BOOK).unwrap();
    // The other sheet owns an unrelated array with relative 3-D references.
    let mut edit = source.edit().unwrap();
    edit.remove_sheet(Selector::Name("Sheet2")).unwrap();
    let source = edit.commit().unwrap().into_package();
    let mut edit = source.edit().unwrap();
    let observers = [
        ("FORMULATEXT(H6)", FormulaCache::String("=H4*H5+5".into())),
        ("LEN(R1)", FormulaCache::Number(8.)),
        (
            "FORMULATEXT(M4)",
            FormulaCache::String("{=TABLE(H5,H4)}".into()),
        ),
        ("ISFORMULA(H6)", FormulaCache::Boolean(true)),
        ("SUM(M4:P4)", FormulaCache::Number(120.)),
        ("M5*2", FormulaCache::Number(50.)),
    ];
    let cell = |i: usize| Reference::new(i as u32, 17).unwrap();
    for (i, (expr, _)) in observers.iter().enumerate() {
        edit.set_formula(sheet, cell(i), expr).unwrap();
    }
    let source = edit.commit().unwrap().into_package();
    let mut edit = source.edit().unwrap();
    for (i, (_, value)) in observers.into_iter().enumerate() {
        edit.set_value(sheet, cell(i), Value::FormulaCache(value))
            .unwrap();
    }
    let source = edit.commit().unwrap().into_package();
    let open = |p: &Package| open_owner(&p.to_bytes().unwrap(), true);
    let mut edit = source.edit().unwrap();
    edit.insert_rows(sheet, 1, 1).unwrap();
    let moved = edit.commit().unwrap();
    let book = open(moved.package());
    caches(
        &book,
        &["/Sheet1/R1", "/Sheet1/R3", "/Sheet1/R4"],
        &[
            ("/Sheet1/M5", "15"),
            ("/Sheet1/R6", "120"),
            ("/Sheet1/R7", "50"),
        ],
    );
    let mut edit = source.edit().unwrap();
    edit.set_value(sheet, Reference::new(3, 11).unwrap(), Value::Number(30.))
        .unwrap();
    let changed = edit.commit().unwrap();
    caches(
        &open(changed.package()),
        &["/Sheet1/M4", "/Sheet1/R5"],
        &[("/Sheet1/R6", "50"), ("/Sheet1/R1", "=H4*H5+5")],
    );
    let restored = changed
        .package()
        .apply_semantic(&changed.patch().semantic().inverse())
        .unwrap();
    caches(
        &open(restored.package()),
        &[],
        &[("/Sheet1/M4", "15"), ("/Sheet1/R5", "120")],
    );
    let undone = changed.package().apply(&changed.patch().inverse()).unwrap();
    assert_eq!(
        undone.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
    let file = open(&source);
    let changed = file
        .set("/Sheet1/H4", props! {Key::wire("value")=>8})
        .unwrap();
    caches(
        &changed,
        &["/Sheet1/H6"],
        &[
            ("/Sheet1/R1", "=H4*H5+5"),
            ("/Sheet1/R2", "8"),
            ("/Sheet1/R5", "120"),
        ],
    );
    let changed = file
        .set("/Sheet1/H6", props! {Key::wire("value")=>8})
        .unwrap();
    caches(
        &changed,
        &[
            "/Sheet1/R1",
            "/Sheet1/R2",
            "/Sheet1/R4",
            "/Sheet1/R5",
            "/Sheet1/R6",
        ],
        &[("/Sheet1/R3", "{=TABLE(H5,H4)}")],
    );
    let changed = file
        .set("/Sheet1/H6", props! {Key::wire("formula")=>"H4*H5+2"})
        .unwrap();
    caches(
        &reopen(&changed),
        &["/Sheet1/R1", "/Sheet1/R2", "/Sheet1/R5", "/Sheet1/R6"],
        &[("/Sheet1/R3", "{=TABLE(H5,H4)}")],
    );
}

#[test]
fn shifted_cross_sheet_corner_invalidates_the_grid_and_its_readers() {
    use litchi_xls::{
        Package,
        cell_values::{FormulaCache, Reference, Selector, Value},
    };
    let source = Package::from_bytes(BOOK).unwrap();
    let sheet = Selector::Name("Sheet1");
    let mut edit = source.edit().unwrap();
    let corner = Reference::new(2, 11).unwrap();
    let reader = Reference::new(2, 17).unwrap();
    edit.set_formula(sheet, corner, "INDEX(Sheet2!A1:A9,5)+H6")
        .unwrap();
    edit.set_formula(sheet, reader, "P7+1").unwrap();
    let mut edit = edit.commit().unwrap().into_package().edit().unwrap();
    for (at, n) in [
        (corner, 39.),
        (reader, 180.),
        (Reference::new(6, 15).unwrap(), 179.),
    ] {
        edit.set_value(sheet, at, Value::FormulaCache(FormulaCache::Number(n)))
            .unwrap();
    }
    let source = edit.commit().unwrap().into_package();
    let mut mixed = source.edit().unwrap();
    mixed.insert_rows(Selector::Name("Sheet2"), 10, 1).unwrap();
    mixed
        .set_value(sheet, Reference::new(6, 11).unwrap(), Value::Number(90.))
        .unwrap();
    let mixed = mixed.commit().unwrap();
    let changed = open_owner(&mixed.package().to_bytes().unwrap(), true);
    caches(
        &changed,
        &["/Sheet1/P7", "/Sheet1/R3"],
        &[("/Sheet1/L3", "39")],
    );
    let mut edit = source.edit().unwrap();
    edit.insert_rows(Selector::Name("Sheet2"), 1, 1).unwrap();
    let result = edit.commit().unwrap();
    let changed = open_owner(&result.package().to_bytes().unwrap(), true);
    caches(
        &changed,
        &["/Sheet1/L3", "/Sheet1/P7", "/Sheet1/R3"],
        &[("/Sheet1/J7", "13")],
    );
    let inverse = result.patch().semantic().inverse();
    let restored = result.package().apply_semantic(&inverse).unwrap();
    assert_eq!(
        restored.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

fn always_calc(bytes: &[u8]) -> bool {
    let reader = litchi_xls::raw::Reader::new(std::io::Cursor::new(bytes)).unwrap();
    reader.xls_worksheet(0).unwrap().data_tables()[1].always_calc()
}

#[test]
fn recalculation_marks_the_table_even_when_its_first_result_is_unchanged() {
    use litchi_xls::{
        Package,
        cell_values::{Reference, Selector, Value},
    };
    assert!(!always_calc(BOOK));
    let source = Package::from_bytes(BOOK).unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_value(
        Selector::Name("Sheet1"),
        Reference::new(4, 11).unwrap(),
        Value::Number(25.),
    )
    .unwrap();
    let changed = edit.commit().unwrap();
    let bytes = changed.package().to_bytes().unwrap();
    caches(
        &open_owner(&bytes, true),
        &["/Sheet1/M5"],
        &[("/Sheet1/M4", "15")],
    );
    assert!(always_calc(&bytes));
    let restored = changed
        .package()
        .apply_semantic(&changed.patch().semantic().inverse())
        .unwrap();
    assert!(!always_calc(&restored.package().to_bytes().unwrap()));
    let file = open_owner(BOOK, true);
    let removed = file.apply(shift("/Sheet1/H4", "up")).unwrap();
    assert!(always_calc(&removed.file().to_bytes().unwrap()));
    assert_eq!(
        removed
            .patch()
            .inverse()
            .apply(removed.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        BOOK
    );
}

#[test]
fn a_substituted_input_does_not_invalidate_the_model_for_every_table() {
    use litchi_xls::{
        Package,
        cell_values::{Reference, Value},
    };
    let source = Package::from_bytes(BOOK).unwrap();
    for other in [3, 14, 20] {
        for reverse in [false, true] {
            let mut changes = [(4, 7), if other == 3 { (3, 7) } else { (2, other) }];
            if reverse {
                changes.reverse();
            }
            let mut edit = source.edit().unwrap();
            for (row, col) in changes {
                let cell = Reference::new(row, col).unwrap();
                if col == 20 {
                    edit.insert_cell("Sheet1", cell, Value::Number(12.))
                        .unwrap();
                } else {
                    edit.set_value("Sheet1", cell, Value::Number(8.)).unwrap();
                }
            }
            let changed = edit.commit().unwrap();
            let bytes = changed.package().to_bytes().unwrap();
            let file = open_owner(&bytes, true);
            caches(
                &file,
                &["/Sheet1/J4", "/Sheet1/J7", "/Sheet1/L3", "/Sheet1/H6"],
                &[
                    ("/Sheet1/M4", "15"),
                    ("/Sheet1/N5", "45"),
                    ("/Sheet1/P7", "165"),
                ],
            );
            assert_eq!(always_calc(&bytes), other == 14);
            assert_eq!(
                text(&file, "/Sheet1/O4"),
                if other == 14 { "" } else { "35" }
            );
        }
    }
}

#[test]
fn trial_values_still_read_the_actual_input_and_ranges_follow_both_changes() {
    use litchi_xls::{
        Package,
        cell_values::{FormulaCache, Reference, Value},
    };
    let source = Package::from_bytes(BOOK).unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_formula("Sheet1", Reference::new(5, 7).unwrap(), "SUM(H4:H5)")
        .unwrap();
    edit.set_formula("Sheet1", Reference::new(3, 8).unwrap(), "H4+1")
        .unwrap();
    let mut edit = edit.commit().unwrap().into_package().edit().unwrap();
    for (r, c, n) in [(3, 9, 13.), (4, 9, 4.), (3, 12, 11.)] {
        edit.set_value(
            "Sheet1",
            Reference::new(r, c).unwrap(),
            Value::FormulaCache(FormulaCache::Number(n)),
        )
        .unwrap();
    }
    let source = edit.commit().unwrap().into_package();
    for rows in [&[3][..], &[3, 4], &[4, 3]] {
        let mut edit = source.edit().unwrap();
        for &row in rows {
            edit.set_value(
                "Sheet1",
                Reference::new(row, 7).unwrap(),
                Value::Number(42.),
            )
            .unwrap();
        }
        let file = open_owner(
            &edit.commit().unwrap().into_package().to_bytes().unwrap(),
            true,
        );
        caches(&file, &["/Sheet1/J4"], &[("/Sheet1/M4", "11")]);
        assert_eq!(
            text(&file, "/Sheet1/J5"),
            if rows.len() == 1 { "4" } else { "" }
        );
    }
}

#[test]
fn deleting_all_outputs_with_a_shift_removes_only_the_selected_owner() {
    for (range, key, other) in [
        ("C4:C7", "C4", "J4"),
        ("J4:J7", "J4", "M4"),
        ("M4:P7", "M4", "J4"),
    ] {
        let source = open_owner(BOOK, false);
        let address = format!("/Sheet1/{range}");
        let mut item = BatchItem::new("remove");
        item.path = Some(address.into());
        item.props = Some(Props::new().with(Key::wire("shift"), "up"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = source.batch([item.clone()], mode).unwrap();
            let output = reopen(commit.file());
            assert_eq!(text(&output, &format!("/Sheet1/{key}")), "");
            let peer = format!("/Sheet1/{other}");
            assert_eq!(text(&output, &peer), text(&source, &peer));
            let bytes = output.to_bytes().unwrap();
            let reader = litchi_xls::raw::Reader::new(std::io::Cursor::new(bytes)).unwrap();
            let sheet = reader.xls_worksheet(0).unwrap();
            assert_eq!(sheet.array_formulas().len(), usize::from(key != "C4"));
            assert_eq!(sheet.data_tables().len(), 1 + usize::from(key == "C4"));
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                BOOK
            );
        }
    }
}

#[test]
fn deleting_a_table_with_a_separate_owner_must_include_that_owner() {
    use litchi_xls::{DataTable, DataTableInputCell, DataTableRange};

    let mut builder = litchi_xls::Builder::new();
    let sheet = builder.add_worksheet("Model").unwrap();
    let table = DataTable::one_variable(
        DataTableRange::new(2, 5, 8, 8).unwrap(),
        false,
        DataTableInputCell::Present { row: 0, col: 0 },
    );
    builder.add_data_table(sheet, 1, 7, table).unwrap();
    builder.write_number(sheet, 6, 8, 101.).unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = open_owner(&bytes, true);
    let err = source.apply(shift("/Model/I3:I6", "up")).unwrap_err();
    assert_eq!(err.property_wire(), Some("Shift"));
    assert!(err.message().contains("data table"));
    let result = source.apply(shift("/Model/H2:I6", "up")).unwrap();
    let output = result.file().to_bytes().unwrap();
    let reader = litchi_xls::raw::Reader::new(std::io::Cursor::new(output)).unwrap();
    assert!(reader.xls_worksheet(0).unwrap().data_tables().is_empty());
    assert_eq!(text(result.file(), "/Model/I2"), "101");
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}
