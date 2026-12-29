//! Stored XLS formula values across whole-line edits.
use super::*;
use litchi_xls::writer::book::{self, Book, Cell, DefinedName, Formula, NameScope, Sheet, Value};

fn formula(row: u32, column: u32, expr: &str, result: f64) -> Cell {
    Cell {
        row,
        column,
        xf: 0,
        value: Value::Number(result),
        formula: Some(Box::new(Formula::parse(expr).unwrap())),
    }
}

fn source(data: Sheet, refs: Sheet, names: &[(&str, &str)]) -> Vec<u8> {
    let book = book::write(&Book {
        sheets: vec![data, refs],
        names: names
            .iter()
            .map(|&(name, expr)| DefinedName {
                name: name.into(),
                builtin: None,
                scope: NameScope::Workbook,
                hidden: false,
                function: false,
                formula: Some(Formula::parse(expr).unwrap().expr),
            })
            .collect(),
        ..Book::default()
    })
    .unwrap();
    assert!(book.findings.is_empty(), "{:?}", book.findings);
    book.package.to_bytes().unwrap()
}

fn insert(kind: &'static str, at: i32) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/Data".into());
    item.kind = Some(kind.into());
    item.index = Some(at);
    item
}

#[test]
fn lookup_results_and_callers_of_position_names_follow_their_inputs() {
    let mut data = Sheet::new("Data");
    for r in 0..6 {
        for c in 0..6 {
            data.cells.push(Cell {
                row: r,
                column: c,
                xf: 0,
                value: Value::Number(f64::from(r) + 1.),
                formula: None,
            });
        }
    }
    data.cells.extend([
        formula(0, 7, "CallerRow", 1.),
        formula(3, 7, "CallerRow", 4.),
        formula(4, 7, "CallerCol", 8.),
    ]);
    let mut refs = Sheet::new("Refs");
    for (i, (expr, value)) in [
        ("INDEX(Data!B1:B6,4)", 4.),
        ("MATCH(5,Data!B1:B6,0)", 5.),
        ("COUNTBLANK(Data!B1:B6)", 0.),
        ("VLOOKUP(3,Data!B1:F6,4,FALSE)", 3.),
        ("HLOOKUP(1,Data!B1:F6,4,FALSE)", 4.),
        ("LOOKUP(3,Data!B1:B6)", 3.),
        ("SUM(INDEX(Data!B1:B6,4),1)", 5.),
        ("INDEX(ValuesAlias,4)", 4.),
        ("SUM(A1:A2)", 9.),
        ("A9+1", 10.),
        ("Data!H4", 4.),
        ("Data!H5", 8.),
        ("SUM(ValuesAlias)", 21.),
        ("MAX(Data!B1:B6)", 6.),
        ("COUNT(Data!B1:B6)", 6.),
        ("SUM(Data!B1:B6,2)+3", 26.),
        ("SUM(Data!B1:B6)+A1", 25.),
    ]
    .iter()
    .enumerate()
    {
        refs.cells.push(formula(i as u32, 0, expr, *value));
    }
    let bytes = source(
        data,
        refs,
        &[
            ("RowHere", "ROW()"),
            ("CallerRow", "RowHere"),
            ("CallerCol", "COLUMN()"),
            ("ValuesHere", "Data!$B$1:$B$6"),
            ("ValuesAlias", "ValuesHere"),
        ],
    );
    let file = open_owner(&bytes, true);
    let down = file
        .apply(cell_moves::shift("/Data/B3:B4", "down"))
        .unwrap();
    cell_moves::caches(
        &reopen(down.file()),
        &["/Refs/A1", "/Refs/A3", "/Refs/A8", "/Refs/A17"],
        &[("/Refs/A13", "21"), ("/Refs/A14", "6"), ("/Refs/A15", "6")],
    );
    let row = file.apply(insert("row", 2)).unwrap();
    let col = row.file().apply(insert("column", 2)).unwrap();
    let changed = reopen(col.file());
    cell_moves::caches(
        &reopen(row.file()),
        &["/Data/H5", "/Refs/A11"],
        &[("/Data/H6", "8"), ("/Refs/A12", "8")],
    );
    cell_moves::caches(
        &changed,
        &["/Data/I5", "/Data/I6", "/Refs/A17"],
        &[
            ("/Data/I1", "1"),
            ("/Refs/A13", "21"),
            ("/Refs/A14", "6"),
            ("/Refs/A15", "6"),
            ("/Refs/A16", "26"),
        ],
    );
    for i in 1..=12 {
        cell_moves::caches(&changed, &[&format!("/Refs/A{i}")], &[]);
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file
            .batch([insert("row", 2), insert("column", 2)], mode)
            .unwrap();
        assert_eq!(
            batch.file().to_bytes().unwrap(),
            col.file().to_bytes().unwrap()
        );
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn random_ranges_only_change_when_the_cut_is_inside() {
    let mut seed = 192u32;
    let mut next = || {
        seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
        (seed >> 16) as u8 % 9
    };
    for rows in [true, false] {
        let point = |n: u8| {
            if rows {
                format!("A{}", n + 1)
            } else {
                format!("{}1", char::from(b'A' + n))
            }
        };
        let mut refs = Sheet::new("Refs");
        let mut spans = Vec::new();
        for i in 0..40 {
            let a = next() * 2;
            let b = a + 2 * (1 + next() % 4);
            spans.push((a, b));
            let range = format!("Data!{}:{}", point(a), point(b));
            refs.cells.push(formula(
                i,
                0,
                &format!("COUNTBLANK({range})"),
                f64::from(b - a + 1),
            ));
            refs.cells.push(formula(i, 1, &format!("SUM({range})"), 0.));
        }
        let mut data = Sheet::new("Data");
        data.cells.push(formula(25, 25, "1+1", 2.));
        let bytes = source(data, refs, &[]);
        let file = open_owner(&bytes, true);
        for at in [1, 7, 13, 19] {
            let mut delete = BatchItem::new("remove");
            delete.path = Some(
                if rows {
                    format!("/Data/row[{}]", at + 1)
                } else {
                    format!("/Data/col[{}]", char::from(b'A' + at))
                }
                .into(),
            );
            for item in [
                insert(if rows { "row" } else { "column" }, i32::from(at)),
                delete,
            ] {
                let edit = file.apply(item).unwrap();
                let after = reopen(edit.file());
                for (i, &(a, b)) in spans.iter().enumerate() {
                    let path = format!("/Refs/A{}", i + 1);
                    let expected = (b - a + 1).to_string();
                    if (a..=b).contains(&at) {
                        cell_moves::caches(&after, &[&path], &[]);
                    } else {
                        cell_moves::caches(&after, &[], &[(&path, &expected)]);
                    }
                    cell_moves::caches(&after, &[], &[(&format!("/Refs/B{}", i + 1), "0")]);
                }
                assert_eq!(
                    edit.patch()
                        .inverse()
                        .apply(edit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    bytes
                );
            }
        }
    }
}

#[test]
fn undo_distinguishes_translated_and_shortened_ranges_at_the_last_row() {
    let mut data = Sheet::new("Data");
    data.cells.extend([
        formula(0, 0, "COUNTBLANK(B65534:B65535)", 2.),
        formula(1, 0, "COUNTBLANK(B65535:B65536)", 2.),
    ]);
    let bytes = source(data, Sheet::new("Refs"), &[]);
    let file = open_owner(&bytes, true);
    let edit = file.apply(insert("row", 10)).unwrap();
    cell_moves::caches(&reopen(edit.file()), &["/Data/A2"], &[("/Data/A1", "2")]);
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn long_formula_results_allow_undo_beyond_the_json_export_limit() {
    let mut data = Sheet::new("Data");
    for row in 0..140 {
        let mut cell = formula(row, 0, r#"REPT("x",4000)&ROW()"#, 0.);
        let text = format!("{}{}", "x".repeat(4000), row + 1);
        cell.value = Value::Text(book::RichText::plain(text));
        data.cells.push(cell);
    }
    let bytes = source(data, Sheet::new("Refs"), &[]);
    let book = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let mut edit = book.edit().unwrap();
    edit.insert_rows(0, 0, 1).unwrap();
    let commit = edit.commit().unwrap();
    let inverse = commit.patch().inverse();
    for patch in [commit.patch().semantic(), inverse.semantic()] {
        let error = patch.to_deterministic_json().unwrap_err();
        assert!(matches!(error, litchi_xls::Error::Refused(_)), "{error}");
        assert!(error.to_string().contains("Apply it in memory"));
        assert!(!error.to_string().contains("fewer lines"));
    }
    let restored = commit.package().apply_semantic(inverse.semantic()).unwrap();
    assert!(restored.package().to_bytes().unwrap() == bytes);
}

// Values after each edit were recalculated in LibreOffice Calc. A writer
// that cannot calculate them must leave an empty, flagged Formula instead.
fn check_results(file: &File, sheet: usize, expected: &[(u32, u32, f64)]) {
    use litchi_core::sheet::{Cell as _, CellValue};
    let book =
        litchi_xls::raw::Reader::new(std::io::Cursor::new(file.to_bytes().unwrap())).unwrap();
    let sheet = book.xls_worksheet(sheet).unwrap();
    for &(row, col, value) in expected {
        let cell = sheet.get_cell(row, col).unwrap();
        if let CellValue::Float(actual) = cell.value() {
            assert_eq!(*actual, value, "{:?}", cell.formula());
        } else {
            assert_eq!(cell.value(), &CellValue::String(String::new()));
            assert!(cell.formula_metadata().unwrap().always_calculate());
        }
    }
}

fn series() -> Sheet {
    let mut data = Sheet::new("Data");
    for row in 0..12 {
        for (column, factor) in [(1, 10.), (2, 100.)] {
            data.cells.push(Cell {
                row,
                column,
                xf: 0,
                value: Value::Number(f64::from(row + 1) * factor),
                formula: None,
            });
        }
    }
    data
}

#[test]
fn indirect_and_offset_follow_changes_outside_their_explicit_references() {
    let mut refs = Sheet::new("Refs");
    refs.cells = vec![
        formula(0, 0, "INDEX(Data!B1:B9,6)", 60.),
        formula(11, 0, "OFFSET(Data!A1,5,1)", 60.),
        formula(12, 0, "A12+1", 61.),
        formula(13, 0, r#"INDIRECT("Refs!A1")+1"#, 61.),
        formula(14, 0, r#"INDIRECT("Data!B6")"#, 60.),
        formula(15, 0, "A15+1", 61.),
        formula(19, 0, "SUM(NOff)", 60.),
        formula(20, 0, "A20+1", 61.),
    ];
    let bytes = source(series(), refs, &[("NOff", "OFFSET(Data!$B$1,5,0)")]);
    let file = open_owner(&bytes, true);
    for item in [insert("row", 2), cell_moves::shift("/Data/B3", "down")] {
        let edit = file.apply(item).unwrap();
        check_results(
            edit.file(),
            1,
            &[
                (11, 0, 50.),
                (12, 0, 51.),
                (13, 0, 51.),
                (14, 0, 50.),
                (15, 0, 51.),
                (19, 0, 50.),
                (20, 0, 51.),
            ],
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    // Inserting after all cells does not disturb the dynamic references.
    let after = file.apply(insert("row", 49)).unwrap();
    cell_moves::caches(
        after.file(),
        &[],
        &[
            ("/Refs/A12", "60"),
            ("/Refs/A15", "60"),
            ("/Refs/A20", "60"),
        ],
    );
}

#[test]
fn indirect_reads_a_cleared_result_even_when_no_input_cell_moves() {
    let mut refs = Sheet::new("Refs");
    refs.cells = vec![
        formula(0, 0, "ROWS(Data!B1:B9)", 9.),
        formula(1, 0, r#"INDIRECT("A1")"#, 9.),
        formula(2, 0, "A2+1", 10.),
    ];
    let mut data = Sheet::new("Data");
    data.cells.push(formula(0, 0, "1+1", 2.));
    let bytes = source(data, refs, &[]);
    let file = open_owner(&bytes, true);
    for item in [insert("row", 2), cell_moves::shift("/Data/B3", "down")] {
        let edit = file.apply(item).unwrap();
        cell_moves::caches(
            edit.file(),
            &["/Refs/A1", "/Refs/A2", "/Refs/A3"],
            &[("/Data/A1", "2")],
        );
    }
}

#[test]
fn three_dimensional_sums_follow_changes_on_every_sheet() {
    let mut refs = Sheet::new("Refs");
    refs.cells.push(formula(0, 0, "INDEX(Data!B1:B9,6)", 60.));
    let mut more = Sheet::new("More");
    more.cells.push(formula(0, 0, "5", 5.));
    let mut last = Sheet::new("Last");
    last.cells = vec![
        formula(0, 0, "SUM(Refs:More!A1)", 65.),
        formula(1, 0, "SUM(Refs:More!$A$1:$A$2)", 65.),
        formula(2, 0, "A2+1", 66.),
        formula(3, 0, "SUM(Before:More!A1)", 65.),
        formula(4, 0, "SUM(Before:Refs!A1)", 60.),
    ];
    let written = book::write(&Book {
        sheets: vec![series(), Sheet::new("Before"), refs, more, last],
        ..Book::default()
    })
    .unwrap();
    assert!(written.findings.is_empty(), "{:?}", written.findings);
    let bytes = written.package.to_bytes().unwrap();
    let file = open_owner(&bytes, true);
    for item in [insert("row", 2), cell_moves::shift("/Data/B3", "down")] {
        let edit = file.apply(item).unwrap();
        check_results(
            edit.file(),
            4,
            &[
                (0, 0, 55.),
                (1, 0, 55.),
                (2, 0, 56.),
                (3, 0, 55.),
                (4, 0, 50.),
            ],
        );
        cell_moves::caches(edit.file(), &[], &[("/More/A1", "5")]);
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn implicit_intersection_tracks_the_formula_and_the_range() {
    let mut data = series();
    data.cells.extend([
        formula(8, 8, "Refs!F5:F12*1", 9.),
        formula(8, 9, "ABS(Refs!F5:F12)", 9.),
        formula(8, 10, "C5:C10*1", 900.),
        formula(8, 11, "IVals", 900.),
    ]);
    data.cells.sort_by_key(|c| (c.row, c.column));
    let mut refs = Sheet::new("Refs");
    for r in 0..12 {
        refs.cells
            .push(formula(r, 5, &(r + 1).to_string(), f64::from(r + 1)));
    }
    refs.cells.extend([
        formula(8, 0, "Data!C5:C10*1", 900.),
        formula(8, 1, "Data!C5:C10", 900.),
        formula(8, 2, "ABS(Data!C5:C10)", 900.),
        formula(8, 3, "IVals", 900.),
        formula(8, 4, "SUM(Data!C5:C10*1)", 900.),
        formula(8, 6, "SUM(IVals)", 4500.),
        formula(8, 7, "A9+1", 901.),
        formula(8, 8, "SUM(Data!C5:C10)", 4500.),
        formula(8, 9, "Alias", 900.),
    ]);
    refs.cells.sort_by_key(|c| (c.row, c.column));
    let bytes = source(
        data,
        refs,
        &[("IVals", "Data!$C$5:$C$10"), ("Alias", "IVals")],
    );
    let file = open_owner(&bytes, true);
    for item in [insert("row", 2), cell_moves::shift("/Data/B3:L3", "down")] {
        let edit = file.apply(item).unwrap();
        check_results(
            edit.file(),
            1,
            &[
                (8, 0, 800.),
                (8, 1, 800.),
                (8, 2, 800.),
                (8, 3, 800.),
                (8, 4, 800.),
                (8, 7, 801.),
                (8, 9, 800.),
            ],
        );
        check_results(edit.file(), 0, &[(9, 8, 10.), (9, 9, 10.)]);
        cell_moves::caches(
            edit.file(),
            &[],
            &[
                ("/Data/K10", "900"),
                ("/Data/L10", "900"),
                ("/Refs/G9", "4500"),
                ("/Refs/I9", "4500"),
            ],
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn horizontal_intersection_distinguishes_columns_from_rows() {
    let mut data = Sheet::new("Data");
    let mut refs = Sheet::new("Refs");
    for c in 4..12 {
        data.cells.push(formula(
            0,
            c,
            &(100 * (c + 1)).to_string(),
            100. * f64::from(c + 1),
        ));
        refs.cells
            .push(formula(5, c, &(c + 1).to_string(), f64::from(c + 1)));
    }
    refs.cells.insert(0, formula(1, 8, "Data!E1:J1*1", 900.));
    data.cells.extend([
        formula(2, 8, "Refs!E6:L6*1", 9.),
        formula(3, 8, "ABS(E1:J1)", 900.),
        formula(4, 8, "SUM(Refs!E6:L6)", 68.),
    ]);
    let bytes = source(data, refs, &[]);
    let file = open_owner(&bytes, true);
    for item in [
        insert("column", 2),
        cell_moves::shift("/Data/C1:C5", "right"),
    ] {
        let edit = file.apply(item).unwrap();
        check_results(edit.file(), 1, &[(1, 8, 800.)]);
        check_results(edit.file(), 0, &[(2, 9, 10.)]);
        cell_moves::caches(edit.file(), &[], &[("/Data/J4", "900"), ("/Data/J5", "68")]);
    }
}

#[test]
fn a_single_line_can_exceed_the_result_history_limit() {
    // Calc changes the suffix from 4 to 5 through 903 to 904 on insertion.
    let mut data = Sheet::new("Data");
    for row in 3..903 {
        let mut cell = formula(row, 0, r#"REPT("x",4000)&ROW()"#, 0.);
        cell.value = Value::Text(book::RichText::plain(format!(
            "{}{}",
            "x".repeat(4000),
            row + 1
        )));
        data.cells.push(cell);
    }
    let bytes = source(data, Sheet::new("Refs"), &[]);
    let file = open_owner(&bytes, true);
    let err = file.apply(insert("row", 2)).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert!(err.message().contains("too many formula results"));
    assert!(!err.message().contains("fewer lines"));
    assert_eq!(file.to_bytes().unwrap(), bytes);

    // A cell shift has an exact inverse without the whole-line patch limit.
    let shifted = file.apply(cell_moves::shift("/Data/A3", "down")).unwrap();
    cell_moves::caches(shifted.file(), &["/Data/A5", "/Data/A904"], &[]);
    assert!(
        shifted
            .patch()
            .inverse()
            .apply(shifted.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
}

#[test]
fn indirect_observes_name_changes_beyond_the_stored_cells() {
    let mut refs = Sheet::new("Refs");
    refs.cells = vec![
        formula(0, 0, r#"ROWS(INDIRECT("NLong"))"#, 40.),
        formula(1, 0, r#"COUNTBLANK(INDIRECT("NLong"))"#, 28.),
        formula(2, 0, "A2+1", 29.),
    ];
    let bytes = source(series(), refs, &[("NLong", "Data!$B$1:$B$40")]);
    let file = open_owner(&bytes, true);
    for (item, delta) in [
        (insert("row", 20), 1.),
        (cell_moves::shift("/Data/B20:B21", "down"), 2.),
    ] {
        let edit = file.apply(item).unwrap();
        check_results(
            edit.file(),
            1,
            &[
                (0, 0, 40. + delta),
                (1, 0, 28. + delta),
                (2, 0, 29. + delta),
            ],
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    let after = file.apply(insert("row", 42)).unwrap();
    cell_moves::caches(after.file(), &[], &[("/Refs/A1", "40"), ("/Refs/A2", "28")]);
}

#[test]
fn offset_follows_its_base_sheet_and_results_cleared_there() {
    let mut refs = Sheet::new("Refs");
    refs.cells = vec![
        formula(0, 0, "INDEX(Data!B1:B9,6)", 60.),
        formula(0, 1, "OFFSET(A2,-1,0)", 60.),
        formula(0, 2, "B1+1", 61.),
    ];
    let mut data = series();
    data.cells.push(formula(12, 9, "OFFSET(Refs!A1,0,0)", 60.));
    let bytes = source(data, refs, &[]);
    let file = open_owner(&bytes, true);
    for item in [insert("row", 0), cell_moves::shift("/Data/B1", "down")] {
        let edit = file.apply(item).unwrap();
        cell_moves::caches(edit.file(), &[], &[("/Refs/B1", "60"), ("/Refs/C1", "61")]);
    }
    let moved = file.apply(insert("row", 0)).unwrap();
    cell_moves::caches(moved.file(), &[], &[("/Data/J14", "60")]);
    for item in [insert("row", 2), cell_moves::shift("/Data/B3", "down")] {
        let edit = file.apply(item).unwrap();
        check_results(edit.file(), 1, &[(0, 0, 50.), (0, 1, 50.), (0, 2, 51.)]);
    }
}

#[test]
fn moving_the_caller_of_a_range_uses_the_new_intersection() {
    let mut data = series();
    data.cells.extend([
        formula(8, 8, "IF(TRUE,Refs!P5:P12,0)", 9.),
        formula(8, 9, "INDEX(Refs!P5:P12,0)", 9.),
        formula(8, 10, "CHOOSE(1,Refs!P5:P12,0)", 9.),
        formula(8, 11, "CHOOSE(1,C5:C10,0)", 900.),
        formula(8, 12, "OFFSET(Refs!P5:P12,0,0)", 9.),
        formula(8, 13, "SUM(OFFSET(Refs!P5,0,0,8,1))", 68.),
        formula(8, 14, "IF(TRUE,OFFSET(Refs!P5,0,0,8,1),0)", 9.),
        formula(8, 15, "ABS((Refs!P5:P12 Refs!P6:P11))", 9.),
        formula(8, 16, "OFFSET(Refs!P5,0,0,1,1)", 5.),
        formula(8, 17, "OFFSET(Refs!P9,0,0,2,1)", 9.),
        formula(8, 18, "OFFSET(Refs!P9,0,0,1+1,1)", 9.),
    ]);
    data.cells.sort_by_key(|c| (c.row, c.column));
    let mut refs = Sheet::new("Refs");
    for r in 4..12 {
        refs.cells
            .push(formula(r, 15, &(r + 1).to_string(), f64::from(r + 1)));
    }
    let bytes = source(data, refs, &[]);
    let file = open_owner(&bytes, true);
    for item in [insert("row", 2), cell_moves::shift("/Data/B3:S3", "down")] {
        let edit = file.apply(item).unwrap();
        check_results(
            edit.file(),
            0,
            &[
                (9, 8, 10.),
                (9, 9, 10.),
                (9, 10, 10.),
                (9, 12, 10.),
                (9, 14, 10.),
                (9, 15, 10.),
                (9, 17, 10.),
                (9, 18, 10.),
            ],
        );
        cell_moves::caches(
            edit.file(),
            &[],
            &[
                ("/Data/L10", "900"),
                ("/Data/N10", "68"),
                ("/Data/Q10", "5"),
            ],
        );
    }
}

#[test]
fn intersect_the_result_of_reference_expressions() {
    let data = series();
    let mut refs = Sheet::new("Refs");
    let cases = [
        "IF(TRUE,Data!C5:C10,0)",
        "CHOOSE(1,Data!C5:C10,0)",
        "INDEX(Data!C5:C10,0)",
        "INDEX(Data!B5:C10,0,2)",
        "ABS(INDEX(Data!C5:C10,0))",
        "IF(TRUE,IVals,0)",
        "NIf",
        "NIx",
        "CHOOSE(1,IF(TRUE,INDEX(IVals,0),0),0)",
        "INDEX(Data!B5:C10,,2)",
    ];
    for (col, expr) in cases.iter().enumerate() {
        refs.cells.push(formula(8, col as u32, expr, 900.));
    }
    refs.cells.extend([
        formula(8, 10, "A9+1", 901.),
        formula(8, 11, "INDEX(Data!C5:C10,MATCH(700,Data!C5:C10,0))", 700.),
        formula(8, 12, "IF(TRUE,INDEX(Data!C5:C10,2),0)", 600.),
        formula(8, 13, "SUM(IF(TRUE,Data!C5:C10,0))", 4500.),
        formula(8, 14, "SUM(CHOOSE(2,IVals,NDoubled))", 1800.),
        formula(8, 16, "INDEX(Data!C5:C10,1):INDEX(Data!C5:C10,6)", 900.),
    ]);
    refs.cells.sort_by_key(|c| (c.row, c.column));
    let bytes = source(
        data,
        refs,
        &[
            ("IVals", "Data!$C$5:$C$10"),
            ("NIf", "IF(TRUE,Data!$C$5:$C$10,0)"),
            ("NIx", "INDEX(Data!$C$5:$C$10,0)"),
            ("NDoubled", "Data!$C$5:$C$10*2"),
        ],
    );
    let file = open_owner(&bytes, true);
    for item in [insert("row", 2), cell_moves::shift("/Data/B3:C3", "down")] {
        let edit = file.apply(item).unwrap();
        let mut expected: Vec<_> = (0..cases.len() as u32).map(|col| (8, col, 800.)).collect();
        expected.extend([(8, 10, 801.), (8, 14, 1600.), (8, 16, 800.)]);
        check_results(edit.file(), 1, &expected);
        cell_moves::caches(
            edit.file(),
            &[],
            &[
                ("/Refs/L9", "700"),
                ("/Refs/M9", "600"),
                ("/Refs/N9", "4500"),
            ],
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn horizontal_index_returns_a_row_until_a_column_is_selected() {
    let mut data = Sheet::new("Data");
    for c in 4..10 {
        data.cells.push(formula(
            0,
            c,
            &(100 * (c + 1)).to_string(),
            100. * f64::from(c + 1),
        ));
    }
    let mut refs = Sheet::new("Refs");
    refs.cells = vec![
        formula(1, 8, "INDEX(Data!E1:J1,1,0)", 900.),
        formula(2, 8, "IF(TRUE,Data!E1:J1,0)", 900.),
        formula(3, 8, "INDEX(Data!E1:J1,1,2)", 600.),
    ];
    let bytes = source(data, refs, &[]);
    let file = open_owner(&bytes, true);
    for item in [insert("column", 2), cell_moves::shift("/Data/C1", "right")] {
        let edit = file.apply(item).unwrap();
        check_results(edit.file(), 1, &[(1, 8, 800.), (2, 8, 800.)]);
        cell_moves::caches(edit.file(), &[], &[("/Refs/I4", "600")]);
    }
}

fn implied_ranges() -> Vec<u8> {
    let mut data = Sheet::new("Data");
    let mut refs = Sheet::new("Refs");
    let number = |row, column, value| Cell {
        row,
        column,
        xf: 0,
        value: Value::Number(value),
        formula: None,
    };
    for i in 0..12 {
        let value = f64::from(1 << i);
        data.cells.push(number(i, 1, value));
        data.cells.push(number(12, i, value));
        refs.cells.push(number(i, 15, f64::from(i + 1)));
        refs.cells.push(number(14, i, f64::from(i + 1)));
    }
    for i in 0..8 {
        refs.cells.push(number(i, 3, 1.));
    }
    refs.cells.extend([
        formula(8, 3, "INDEX(Data!B1:B9,6)", 32.),
        formula(0, 0, r#"SUMIF(P1:P10,">0",Data!B1:B4)"#, 1023.),
        formula(1, 0, r#"AVERAGEIF(A15:J15,">0",Data!A13)"#, 102.3),
        formula(2, 0, "LOOKUP(9,P1:P10,Data!B1:B4)", 256.),
        formula(3, 0, r#"SUMIF(Criteria,">0",Amounts)"#, 1023.),
        formula(4, 0, "A1+1", 1024.),
        formula(5, 0, r#"SUMIF(P1:P10,">0",D1:D4)"#, 40.),
        formula(6, 0, "AverageAmount", 102.3),
        formula(7, 0, r#"SUMIF(P1:P4,">0",Data!$B$1:$B$4)"#, 15.),
        formula(8, 0, r#"AVERAGEIF(P1:P4,">0",Data!B1:B4)"#, 3.75),
        formula(9, 0, "LOOKUP(3,P1:P4,Data!B1:B4)", 4.),
        formula(10, 0, r#"SUMIFS(Data!B1:B4,P1:P4,">0")"#, 15.),
        formula(11, 0, r#"SUMIF(P1:P10,">0")"#, 55.),
    ]);
    data.cells.sort_by_key(|c| (c.row, c.column));
    refs.cells.sort_by_key(|c| (c.row, c.column));
    source(
        data,
        refs,
        &[
            ("Criteria", "Refs!$P$1:$P$10"),
            ("Amounts", "Data!$B$1:$B$2"),
            (
                "AverageAmount",
                r#"AVERAGEIF(Refs!$P$1:$P$10,">0",Data!$B$1)"#,
            ),
        ],
    )
}

#[test]
fn implied_sum_range_follows_inserted_rows() {
    let bytes = implied_ranges();
    let file = open_owner(&bytes, true);
    let edit = file.apply(insert("row", 6)).unwrap();
    cell_moves::caches(
        edit.file(),
        &["/Refs/A1"],
        &[
            ("/Refs/A8", "15"),
            ("/Refs/A9", "3.75"),
            ("/Refs/A10", "4"),
            ("/Refs/A11", "15"),
        ],
    );
    check_results(edit.file(), 1, &[(0, 0, 511.)]);
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn implied_average_range_follows_inserted_columns() {
    let file = open_owner(&implied_ranges(), true);
    for item in [insert("column", 6), cell_moves::shift("/Data/G13", "right")] {
        let edit = file.apply(item).unwrap();
        cell_moves::caches(edit.file(), &["/Refs/A2"], &[("/Refs/A12", "55")]);
        check_results(edit.file(), 1, &[(1, 0, 511. / 9.)]);
    }
}

#[test]
fn implied_lookup_range_follows_cell_insertions_and_removals() {
    let file = open_owner(&implied_ranges(), true);
    for (direction, sum, lookup) in [("down", 255., 64.), ("up", 3903., 1024.)] {
        let edit = file
            .apply(cell_moves::shift("/Data/B7:B8", direction))
            .unwrap();
        cell_moves::caches(edit.file(), &["/Refs/A3", "/Refs/A1"], &[]);
        check_results(edit.file(), 1, &[(2, 0, lookup), (0, 0, sum)]);
    }
}

#[test]
fn implied_ranges_follow_names_and_named_calls() {
    let file = open_owner(&implied_ranges(), true);
    let edit = file.apply(insert("row", 6)).unwrap();
    cell_moves::caches(edit.file(), &["/Refs/A4", "/Refs/A7"], &[]);
}

#[test]
fn implied_range_invalidates_the_dependent() {
    let file = open_owner(&implied_ranges(), true);
    let edit = file.apply(cell_moves::shift("/Data/B7", "down")).unwrap();
    cell_moves::caches(edit.file(), &["/Refs/A5"], &[]);
}

#[test]
fn implied_range_observes_an_emptied_result_on_an_unmoved_sheet() {
    let file = open_owner(&implied_ranges(), true);
    let edit = file.apply(cell_moves::shift("/Data/B2", "down")).unwrap();
    cell_moves::caches(edit.file(), &["/Refs/D9", "/Refs/A6"], &[]);
    check_results(edit.file(), 1, &[(5, 0, 24.)]);
}
