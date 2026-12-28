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
    }
    let restored = commit.package().apply_semantic(inverse.semantic()).unwrap();
    assert!(restored.package().to_bytes().unwrap() == bytes);
}
