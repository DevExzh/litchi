//! Rectangular shifts through the same command channel as worksheet edits.
use super::*;
use litchi_ops::{
    ItemResult, Key, Props,
    batch::{Options, Unsupported},
};

pub(super) fn shift(path: &'static str, direction: &'static str) -> BatchItem<'static> {
    let add = matches!(direction, "down" | "right");
    let mut item = BatchItem::new(if add { "add" } else { "remove" });
    if add {
        item.kind = Some("cell".into());
        item.parent = Some(path.into());
    } else {
        item.path = Some(path.into());
    }
    item.props = Some(Props::new().with(Key::wire("Shift"), direction));
    item
}

pub(super) fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

#[test]
fn only_selected_cells_and_references_move() {
    let file = open_owner(&fixture(), true)
        .set("/Data/B2", props! {Key::wire("font.bold")=>true})
        .unwrap()
        .set("/Data/C2", props! {Key::wire("value")=>7})
        .unwrap()
        .set("/Data/B4", props! {Key::wire("formula")=>"$B$2+C2"})
        .unwrap()
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Point")
                .prop(Key::wire("ref"), "Data!$B$2"),
        )
        .unwrap()
        .file;
    let bytes = file.to_bytes().unwrap();
    for eager in [true, false] {
        for (dir, cell, formula, expr) in [
            ("down", "/Data/B3", "/Data/B5", "$B$3+C2"),
            ("right", "/Data/C2", "/Data/B4", "$C$2+D2"),
        ] {
            let commit = open_owner(&bytes, eager)
                .apply(shift("/Data/B2", dir))
                .unwrap();
            let book = reopen(commit.file());
            assert_eq!(property(&book, cell, "font.bold").as_deref(), Some("true"));
            assert_eq!(text(&book, cell), "2.5");
            assert_eq!(property(&book, formula, "formula").as_deref(), Some(expr));
            assert_eq!(
                property(&book, "/namedrange[Point]", "ref").unwrap(),
                format!("'Data'!{}", &expr[..4])
            );
            assert_eq!(text(&book, "/Notes/C3"), "note");
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
        }
    }
}

#[test]
fn excel_trims_whole_edges_of_partially_deleted_references() {
    let source = open_owner(&fixture(), true);
    for (dir, expected) in [
        ("down", "SUM(A3:C4)+SUM(B2:C7)+SUM(A2:B5)"),
        ("up", "SUM(A3:A4)+SUM(B2:C3)+SUM(A2:B5)"),
        ("left", "SUM(A3:A4)+SUM(B2:C5)+SUM(A2:B5)"),
        ("right", "SUM(A3:E4)+SUM(B2:C5)+SUM(A2:B5)"),
    ] {
        let file = source
            .set(
                "/Data/J1",
                props! {Key::wire("formula")=>"SUM(A3:C4)+SUM(B2:C5)+SUM(A2:B5)"},
            )
            .unwrap();
        let commit = file.apply(shift("/Data/B3:C4", dir)).unwrap();
        assert_eq!(
            property(&reopen(commit.file()), "/Data/J1", "formula").as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn shifted_add_and_delete_are_one_reversible_batch_in_both_modes() {
    let source = open_owner(&fixture(), true);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut add = shift("/Data", "right");
        add.props.as_mut().unwrap().push(Key::wire("ref"), "A1");
        add.props.as_mut().unwrap().push(Key::wire("value"), "new");
        let staged = source.apply(add.clone()).unwrap();
        assert_eq!(text(staged.file(), "/Data/A1"), "new");
        assert_eq!(text(staged.file(), "/Data/B1"), "seed");
        let commit = source
            .batch([add, shift("/Data/A1", "left")], mode)
            .unwrap();
        assert!(
            commit
                .value()
                .iter()
                .all(|item| matches!(item,ItemResult::Applied(a) if a.changed))
        );
        assert_eq!(text(&reopen(commit.file()), "/Data/A1"), "seed");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            fixture()
        );
    }
}

#[test]
fn shift_refusals_keep_the_key_and_never_overwrite_a_neighbor() {
    let source = open_owner(&fixture(), true)
        .set("/Data/IV4", props! {Key::wire("value")=>3})
        .unwrap();
    let bytes = source.to_bytes().unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for reverse in [true, false] {
        let mut add = shift("/Data/B4", "right");
        if reverse {
            add.props = Some(
                Props::new()
                    .with(Key::wire("value"), "kept")
                    .with(Key::wire("Shift"), "right"),
            );
        } else {
            add.props.as_mut().unwrap().push(Key::wire("value"), "kept");
        }
        let err = source.apply(add.clone()).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("Shift"));
        assert_eq!(source.to_bytes().unwrap(), bytes);
        let applied = source.apply_with(add.clone(), &warn).unwrap();
        assert_eq!(applied.value().warnings[0].property_wire(), Some("Shift"));
        assert_eq!(text(applied.file(), "/Data/B4"), "kept");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = source.batch_with([add.clone()], &warn.mode(mode)).unwrap();
            assert_eq!(text(commit.file(), "/Data/IV4"), "3");
            assert_eq!(text(commit.file(), "/Data/B4"), "kept");
        }
    }
    let mut bad = shift("/Data/B4", "right");
    bad.props = Some(
        Props::new()
            .with(Key::wire("sHiFt"), "up")
            .with(Key::wire("value"), "bad"),
    );
    let err = source.apply_with(bad, &warn).unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    assert_eq!(err.property_wire(), Some("sHiFt"));
}

#[test]
fn deleted_references_and_dependent_cached_results_on_other_sheets() {
    use litchi_xls::writer::book::{self, Book, Cell, Formula, RichText, Sheet, Value};
    let mut archive = Sheet::new("Archive");
    for (row, expr, value) in [
        (0, "Data!B2", Value::Number(1.0)),
        (1, "A1&\"x\"", Value::Text(RichText::plain("1x"))),
    ] {
        archive.cells.push(Cell {
            row,
            column: 0,
            xf: 0,
            value,
            formula: Some(Box::new(Formula::parse(expr).unwrap())),
        });
    }
    let mut data = Sheet::new("Data");
    data.cells.push(Cell {
        row: 1,
        column: 1,
        xf: 0,
        value: Value::Number(1.0),
        formula: None,
    });
    let mut independent = Sheet::new("Independent");
    independent.cells.push(Cell {
        row: 0,
        column: 0,
        xf: 0,
        value: Value::Text(RichText::plain("kept")),
        formula: Some(Box::new(Formula::parse("\"kept\"").unwrap())),
    });
    let written = book::write(&Book {
        sheets: vec![data, archive, independent],
        ..Book::default()
    })
    .unwrap();
    assert!(written.findings.is_empty(), "{:?}", written.findings);
    let bytes = written.package.to_bytes().unwrap();
    let file = open_owner(&bytes, true);
    let commit = file.apply(shift("/Data/B2", "left")).unwrap();
    let reopened = reopen(commit.file());
    assert_eq!(
        property(&reopened, "/Independent/A1", "cachedValue").as_deref(),
        Some("kept")
    );
    assert!(
        property(&reopened, "/Archive/A1", "formula")
            .unwrap()
            .contains("#REF!")
    );
    assert_ne!(
        property(&reopened, "/Archive/A1", "cachedValue").as_deref(),
        Some("1")
    );
    assert_ne!(
        property(&reopened, "/Archive/A2", "cachedValue").as_deref(),
        Some("1x")
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn worksheet_features_and_a_split_rule_follow_their_cells() {
    let mut file = litchi_ops::open_bytes(fixture()).unwrap();
    for node in [
        NewNode::wire("comment")
            .prop(Key::wire("ref"), "B2")
            .prop(Key::wire("text"), "Check"),
        NewNode::wire("hyperlink")
            .prop(Key::wire("ref"), "B3")
            .prop(Key::wire("url"), "https://example.com/")
            .prop(Key::wire("tooltip"), "Open"),
        NewNode::wire("validation")
            .prop(Key::wire("ref"), "B2:B3")
            .prop(Key::wire("type"), "list")
            .prop(Key::wire("formula1"), "Tea,Coffee"),
        NewNode::wire("conditionalformatting")
            .prop(Key::wire("ref"), "B2:C4")
            .prop(Key::wire("type"), "duplicateValues")
            .prop(Key::wire("fill"), "FF0000"),
    ] {
        file = file.add("/Data", node).unwrap().file;
    }
    let file = file
        .set("/Data/B6:C6", props! {Key::wire("merge")=>true})
        .unwrap();
    let commit = file.apply(shift("/Data/B2:C2", "down")).unwrap();
    let book = reopen(commit.file());
    for (path, want) in [
        ("/Data/comment[1]", "B3"),
        ("/Data/hyperlink[1]", "B4"),
        ("/Data/validation[1]", "B3:B4"),
        ("/Data/cf[1]", "B3:C5"),
    ] {
        assert_eq!(
            property(&book, path, "ref").as_deref(),
            Some(want),
            "{path}"
        );
    }
    assert_eq!(
        property(&book, "/Data/C7", "merge").as_deref(),
        Some("B7:C7")
    );
    let dropped = book.apply(shift("/Data/B3:C4", "up")).unwrap();
    let deleted = reopen(dropped.file());
    for feature in ["comment", "hyperlink", "validation"] {
        assert_eq!(deleted.query(feature).unwrap().count(), 0);
    }
    assert_eq!(
        property(&deleted, "/Data/cf[1]", "ref").as_deref(),
        Some("B3:C3")
    );
}

#[test]
fn cut_array_is_named_at_the_failing_item() {
    let mut writer = litchi_xls::Builder::new();
    let sheet = writer.add_worksheet("Data").unwrap();
    writer
        .write_array_formula(
            sheet,
            litchi_xls::formula_metadata::Range::try_new(6, 1, 7, 2).unwrap(),
            "A1+7",
        )
        .unwrap();
    let bytes = writer.build().unwrap().to_bytes().unwrap();
    let source = open_owner(&bytes, false);
    let first = shift("/Data/B4:C4", "down");
    let second = shift("/Data/B6", "down");
    let error = source
        .batch([first.clone(), second.clone()], BatchMode::Atomic)
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert!(error.message().contains("array formula"), "{error}");
    assert_eq!(source.to_bytes().unwrap(), bytes);
    let partial = source
        .batch([first, second], BatchMode::BestEffort)
        .unwrap();
    assert!(matches!(partial.value()[1], ItemResult::Failed(_)));
    assert_eq!(
        property(partial.file(), "/Data/B8", "arrayref").as_deref(),
        Some("B8:C9")
    );
}

#[test]
fn intact_shared_formulas_rebase_the_mixed_reference() {
    use litchi_xls::formula_metadata::{Cell, Range};
    let mut builder = litchi_xls::Builder::new();
    let index = builder.add_worksheet("Data").unwrap();
    let cells = [Cell::new(1, 1), Cell::new(2, 1)];
    builder
        .write_shared_formula(
            index,
            Range::try_new(1, 1, 2, 1).unwrap(),
            cells[0],
            "$A2*2",
            &cells,
        )
        .unwrap();
    let source = open_owner(&builder.build().unwrap().to_bytes().unwrap(), true);
    let result = source.apply(shift("/Data/B2", "down")).unwrap();
    let book = reopen(result.file());
    for (path, reference) in [("/Data/B3", "$A2"), ("/Data/B4", "$A3")] {
        let expression = property(&book, path, "formula").unwrap();
        assert!(expression.contains(reference), "{path} {expression}");
    }
    let deleted = source.apply(shift("/Data/B2:B3", "up")).unwrap();
    let cleared = reopen(deleted.file());
    for path in ["/Data/B2", "/Data/B3"] {
        assert!(property(&cleared, path, "formula").is_none());
    }
    for (at, direction, first, last) in [
        ("/Data/B3", "down", ("/Data/B2", "$A2"), ("/Data/B4", "$A3")),
        ("/Data/A3", "down", ("/Data/B2", "$A2"), ("/Data/B3", "$A4")),
        ("/Data/B2", "up", ("/Data/B2", "$A3"), ("/Data/B2", "$A3")),
        ("/Data/A3", "up", ("/Data/B2", "$A2"), ("/Data/B3", "#REF!")),
    ] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = source.batch([shift(at, direction)], mode).unwrap();
            let book = reopen(commit.file());
            for (path, reference) in [first, last] {
                let expression = property(&book, path, "formula").unwrap();
                assert!(expression.contains(reference), "{path} {expression}");
            }
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                source.to_bytes().unwrap()
            );
        }
    }
}

pub(super) fn with_rule(kind: &'static str, target: &str, expression: &str) -> File {
    let node = if kind == "cf" {
        NewNode::wire("cf")
            .prop(Key::wire("type"), "expression")
            .prop(Key::wire("formula"), expression)
            .prop(Key::wire("fill"), "FF0000")
    } else {
        NewNode::wire("validation")
            .prop(Key::wire("type"), "custom")
            .prop(Key::wire("formula1"), expression)
    };
    open_owner(&fixture(), true)
        .set("/Data/B6", props! {Key::wire("value")=>3})
        .unwrap()
        .set("/Data/F2", props! {Key::wire("value")=>6})
        .unwrap()
        .add("/Data", node.prop(Key::wire("ref"), target))
        .unwrap()
        .file
}

#[test]
fn shifts_rebase_rule_inputs_on_the_first_cell() {
    for (kind, key) in [("cf", "formula"), ("validation", "formula1")] {
        for (range, expr, selection, direction, expected) in [
            ("B3:B8", "A3>0", "/Data/B3:B4", "up", "A5>0"),
            ("B6:B9", "B7>0", "/Data/B3:B4", "down", "B9>0"),
            ("B2:B10", "B2>1", "/Data/B3:B4", "down", "B2>1"),
            ("A20:A21", "B3>1", "/Data/B3:B4", "up", "#REF!>1"),
            ("T1:X1", "$C$2>1", "/Data/C2:D2", "left", "#REF!>1"),
            ("A20:A24", "B3>1", "/Data/B3:B4", "down", "B5>1"),
            ("B6:B9", "A6>5", "/Data/B3:B4", "down", "A6>5"),
            ("A20:A24", "$B6>1", "/Data/B3:B4", "up", "$B4>1"),
            ("T1:X1", "C$2>1", "/Data/C2:D2", "right", "E$2>1"),
            ("T1:X1", "F2>1", "/Data/C2:D2", "left", "D2>1"),
            ("A20", "SUM(B2:B7)>1", "/Data/B3:B4", "down", "SUM(B2:B9)>1"),
        ] {
            let source = with_rule(kind, range, expr);
            let commit = source.apply(shift(selection, direction)).unwrap();
            let path = format!("/Data/{kind}[1]");
            let actual = property(&reopen(commit.file()), &path, key).unwrap();
            assert_eq!(
                actual,
                format!("({expected})"),
                "{kind} {range} {direction}"
            );
        }
    }
}

#[test]
fn unrelated_mixed_rule_is_preserved() {
    for (kind, key) in [("cf", "formula"), ("validation", "formula1")] {
        let source = with_rule(kind, "B1:D4", "$A1>5")
            .set("/Data/X50", props! {Key::wire("value")=>9})
            .unwrap();
        let commit = source.apply(shift("/Data/X50", "right")).unwrap();
        assert_eq!(
            property(&reopen(commit.file()), &format!("/Data/{kind}[1]"), key).as_deref(),
            Some("($A1>5)")
        );
    }
}

#[test]
fn split_rule_is_refused_without_publishing_a_shift() {
    for (kind, name) in [("cf", "conditional format"), ("validation", "validation")] {
        for (range, expr, selection, direction) in [
            ("B2:B10", "A2>5", "/Data/B3:B4", "down"),
            ("A2:A10", "B2>0", "/Data/B3:B4", "down"),
            ("B2:B10", "A2>5", "/Data/B3:B4", "up"),
            ("A20:A24", "B3>1", "/Data/B3:B4", "up"),
            ("B6:B9 D6:D7", "A6>1", "/Data/B3:B4", "down"),
            ("F1:I3", "F2>1", "/Data/C2:D2", "right"),
            ("B1:J1", "B2>0", "/Data/C2:D2", "left"),
            ("A6:C9", "$D$1>1", "/Data/B3:B4", "up"),
            ("H20:H24", "B4>1", "/Data/B8:B9", "down"),
            ("V4:X4", "A2>1", "/Data/C2:D2", "right"),
            ("D11:D13", "B1>1", "/Data/B3:B4", "up"),
        ] {
            let source = with_rule(kind, range, expr)
                .set("/Data/B10", props! {Key::wire("value")=>8})
                .unwrap();
            let before = source.to_bytes().unwrap();
            let err = source.apply(shift(selection, direction)).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert!(err.message().contains(name), "{err}");
            assert_eq!(err.property_wire(), Some("Shift"));
            assert_eq!(source.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn shared_area_far_from_the_shift_does_not_block_it() {
    use litchi_xls::formula_metadata::{Cell, Range};
    let mut builder = litchi_xls::Builder::new();
    let index = builder.add_worksheet("Data").unwrap();
    let cells = [Cell::new(1, 2), Cell::new(2, 2)];
    builder
        .write_shared_formula(
            index,
            Range::try_new(1, 2, 2, 2).unwrap(),
            cells[0],
            "SUM(A2:B2)",
            &cells,
        )
        .unwrap();
    builder.write_number(index, 49, 23, 17.).unwrap();
    let source = open_owner(&builder.build().unwrap().to_bytes().unwrap(), true);
    let shifted = source.apply(shift("/Data/X50", "right")).unwrap();
    let book = reopen(shifted.file());
    assert_eq!(text(&book, "/Data/Y50"), "17");
    for path in ["/Data/C2", "/Data/C3"] {
        assert_eq!(
            property(&book, path, "formula"),
            property(&source, path, "formula")
        );
    }
}
#[test]
fn unchanged_formula_inputs_keep_numeric_and_string_results() {
    use litchi_xls::writer::book::{self, Book, Cell, Formula, RichText, Sheet, Value};
    let mut data = Sheet::new("Data");
    let mut other = Sheet::new("Other");
    let mut refs = Sheet::new("Refs");
    let string = || Value::Text(RichText::plain("kept"));
    let cell = |row, column, value, expr: &str| Cell {
        row,
        column,
        xf: 0,
        value,
        formula: (!expr.is_empty()).then(|| Box::new(Formula::parse(expr).unwrap())),
    };
    data.cells = vec![
        cell(1, 1, Value::Number(1.), ""),
        cell(2, 1, Value::Number(2.), ""),
        cell(3, 1, Value::Number(3.), ""),
        cell(4, 1, string(), "\"kept\""),
        cell(5, 1, Value::Number(4.), "B4+1"),
    ];
    other.cells = vec![cell(0, 0, Value::Number(7.), "")];
    refs.cells = vec![
        cell(0, 0, Value::Number(7.), "Other!A1"),
        cell(1, 0, string(), "\"kept\""),
        cell(2, 0, Value::Number(3.), "Data!B4"),
        cell(3, 0, Value::Number(6.), "SUM(Data!B2:B4)"),
        cell(4, 0, Value::Number(7.), "A4+1"),
        cell(5, 0, Value::Number(13.), "SUM(A4:A5)"),
        cell(6, 0, Value::Text(RichText::plain("6x")), "A4&\"x\""),
    ];
    let mut untouched = Sheet::new("Untouched");
    for n in 0..96 {
        untouched
            .cells
            .push(cell(n, 0, Value::Number(7.), "Other!A1"));
    }
    let written = book::write(&Book {
        sheets: vec![data, other, refs, untouched],
        ..Book::default()
    })
    .unwrap();
    assert!(written.findings.is_empty());
    let bytes = written.package.to_bytes().unwrap();
    let source = open_owner(&bytes, true);
    let shifted = source.apply(shift("/Data/B3", "up")).unwrap();
    let file = reopen(shifted.file());
    for (path, value) in [
        ("/Refs/A1", "7"),
        ("/Refs/A2", "kept"),
        ("/Refs/A3", "3"),
        ("/Data/B4", "kept"),
        ("/Data/B5", "4"),
    ] {
        assert_eq!(
            property(&file, path, "cachedValue").as_deref(),
            Some(value),
            "{path}"
        );
    }
    for n in 1..=96 {
        let path = format!("/Untouched/A{n}");
        assert_eq!(
            property(&file, &path, "cachedValue").as_deref(),
            Some("7"),
            "{path}"
        );
    }
    assert_eq!(
        shifted
            .patch()
            .inverse()
            .apply(shifted.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    for path in ["/Refs/A4", "/Refs/A5", "/Refs/A6", "/Refs/A7"] {
        assert_eq!(property(&file, path, "cachedValue"), None, "{path}");
    }
}

#[test]
fn excel_keeps_a_single_anchor_for_backward_references_at_the_cut() {
    for (kind, key) in [("cf", "formula"), ("validation", "formula1")] {
        for (target, expression, selection, direction, expected) in [
            ("D23:D24", "B2>1", "/Data/B3:B4", "down", "B2>1"),
            (
                "D11:D12",
                "SUM(B2:B7)>1",
                "/Data/B3:B4",
                "down",
                "SUM(B2:B9)>1",
            ),
            ("W4:X4", "B2>1", "/Data/C2:D2", "right", "B2>1"),
            ("T1:X1", "C2>1", "/Data/C2:D2", "left", "#REF!>1"),
            (
                "V2:W2",
                "SUM(B2:G2)>1",
                "/Data/C2:D2",
                "right",
                "SUM(B2:I2)>1",
            ),
        ] {
            let source = with_rule(kind, target, expression);
            let commit = source.apply(shift(selection, direction)).unwrap();
            let actual = property(&reopen(commit.file()), &format!("/Data/{kind}[1]"), key);
            assert_eq!(
                actual,
                Some(format!("({expected})")),
                "{target}, {direction}"
            );
        }
    }
}

fn position_book() -> Vec<u8> {
    use litchi_xls::writer::book::{self, Book, Cell, Formula, RichText, Sheet, Value};
    let mut data = Sheet::new("Data");
    let mut refs = Sheet::new("Refs");
    let number = Value::Number;
    let string = |s| Value::Text(RichText::plain(s));
    let cell = |row, column, value, expr: &str| Cell {
        row,
        column,
        xf: 0,
        value,
        formula: (!expr.is_empty()).then(|| Box::new(Formula::parse(expr).unwrap())),
    };
    for row in 1..=5 {
        data.cells
            .push(cell(row, 0, number(f64::from(row)), "ROW()-1"));
    }
    data.cells.extend([
        cell(4, 1, number(17.), ""),
        cell(4, 2, number(3.), "COLUMN()"),
        cell(4, 3, number(17.), "B5"),
        cell(4, 4, number(1.), "ROW(A1)"),
        cell(4, 5, number(17.), "OFFSET(B5,0,0)"),
        cell(4, 6, number(17.), "INDIRECT(\"B5\")"),
        cell(4, 7, string("$B$5"), "CELL(\"address\",B5)"),
    ]);
    data.cells.sort_by_key(|c| (c.row, c.column));
    refs.cells = vec![
        cell(0, 0, number(5.), "ROW(Data!B5)"),
        cell(1, 0, number(6.), "A1+1"),
        cell(2, 0, string("$B$5"), "ADDRESS(ROW(Data!B5),2)"),
        cell(3, 0, number(18.), "ROW(Data!A1)+Data!B5"),
        cell(4, 0, number(2.), "COLUMN(Data!B5)"),
        cell(5, 0, number(2.), "ROWS(Data!B5:B6)"),
        cell(6, 0, number(2.), "COLUMNS(Data!B5:C5)"),
        cell(7, 0, number(17.), "OFFSET(Data!B5,0,0)"),
        cell(8, 0, number(4.), "Data!A5"),
        cell(9, 0, number(17.), "Data!B5"),
    ];
    let written = book::write(&Book {
        sheets: vec![data, refs],
        ..Book::default()
    })
    .unwrap();
    assert!(written.findings.is_empty(), "{:?}", written.findings);
    written.package.to_bytes().unwrap()
}

pub(super) fn caches(file: &File, cleared: &[&str], kept: &[(&str, &str)]) {
    for path in cleared {
        assert_eq!(property(file, path, "cachedValue"), None, "{path}");
    }
    for &(path, expected) in kept {
        assert_eq!(
            property(file, path, "cachedValue").as_deref(),
            Some(expected),
            "{path}"
        );
    }
}

#[test]
fn moved_position_functions_and_their_dependents_lose_stale_caches() {
    let bytes = position_book();
    let source = open_owner(&bytes, true);
    caches(&source, &[], &[("/Data/A4", "3"), ("/Refs/A3", "$B$5")]);
    let up = source.apply(shift("/Data/A3", "up")).unwrap();
    caches(
        &reopen(up.file()),
        &["/Data/A3", "/Data/A4", "/Data/A5", "/Refs/A9"],
        &[("/Data/A2", "1"), ("/Refs/A1", "5")],
    );
    let down = source.apply(shift("/Data/B3:B4", "down")).unwrap();
    caches(
        &reopen(down.file()),
        &[
            "/Refs/A1", "/Refs/A2", "/Refs/A3", "/Refs/A6", "/Refs/A8", "/Data/F5", "/Data/H5",
        ],
        &[
            ("/Refs/A4", "18"),
            ("/Refs/A10", "17"),
            ("/Data/D5", "17"),
            ("/Data/E5", "1"),
        ],
    );
    let moved_only = source.apply(shift("/Data/F5:H5", "down")).unwrap();
    caches(
        &reopen(moved_only.file()),
        &["/Data/F6", "/Data/G6", "/Data/H6", "/Refs/A8"],
        &[("/Refs/A10", "17")],
    );
    for (dir, moved) in [("right", "/Data/D5"), ("left", "/Data/B5")] {
        let commit = source.apply(shift("/Data/B5", dir)).unwrap();
        let file = reopen(commit.file());
        caches(&file, &[moved, "/Refs/A5", "/Refs/A7"], &[]);
        if dir == "right" {
            caches(
                &file,
                &["/Data/G5", "/Data/H5", "/Data/I5"],
                &[("/Data/E5", "17"), ("/Data/F5", "1")],
            );
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn axis_edits_use_the_same_position_check_and_restore_caches_on_undo() {
    let source = litchi_xls::Package::from_bytes(&position_book()).unwrap();
    for rows in [true, false] {
        let mut edit = source.edit().unwrap();
        if rows {
            edit.insert_rows(0, 2, 2).unwrap();
        } else {
            edit.insert_columns(0, 1, 1).unwrap();
        }
        let commit = edit.commit().unwrap();
        let after = commit.package();
        let file = open_owner(&after.to_bytes().unwrap(), true);
        if rows {
            caches(
                &file,
                &[
                    "/Data/A5", "/Data/A7", "/Data/F7", "/Data/G7", "/Data/H7", "/Refs/A1",
                    "/Refs/A2", "/Refs/A3", "/Refs/A6", "/Refs/A8", "/Refs/A9",
                ],
                &[
                    ("/Data/A2", "1"),
                    ("/Data/C7", "3"),
                    ("/Data/D7", "17"),
                    ("/Data/E7", "1"),
                    ("/Refs/A4", "18"),
                    ("/Refs/A10", "17"),
                ],
            );
        } else {
            caches(
                &file,
                &[
                    "/Data/D5", "/Data/G5", "/Data/H5", "/Data/I5", "/Refs/A5", "/Refs/A7",
                    "/Refs/A8",
                ],
                &[
                    ("/Data/A5", "4"),
                    ("/Data/E5", "17"),
                    ("/Refs/A4", "18"),
                    ("/Refs/A10", "17"),
                ],
            );
        }
        let inverse = commit.patch().inverse();
        let wire = inverse.semantic().to_deterministic_json().unwrap();
        let patch = litchi_xls::cell_values::SemanticPatch::from_deterministic_json(&wire).unwrap();
        let restored = after.apply_semantic(&patch).unwrap();
        assert!(restored.package().to_bytes().unwrap() == source.to_bytes().unwrap());
        let recovered = open_owner(&restored.package().to_bytes().unwrap(), true);
        caches(
            &recovered,
            &[],
            &[
                ("/Data/A5", "4"),
                ("/Data/C5", "3"),
                ("/Data/H5", "$B$5"),
                ("/Refs/A1", "5"),
                ("/Refs/A2", "6"),
                ("/Refs/A3", "$B$5"),
                ("/Refs/A7", "2"),
            ],
        );
        assert!(
            after.apply(&inverse).unwrap().package().to_bytes().unwrap()
                == source.to_bytes().unwrap()
        );
    }
}

#[test]
fn deleting_an_empty_axis_invalidates_position_results_and_replays() {
    use litchi_xls::writer::book::{self, Book, Cell, Formula, Sheet, Value};
    let mut data = Sheet::new("Data");
    for (column, expr, value) in [(3, "ROW()+COLUMN()", 8.), (4, "D4+1", 9.), (5, "1+1", 2.)] {
        data.cells.push(Cell {
            row: 3,
            column,
            xf: 0,
            value: Value::Number(value),
            formula: Some(Box::new(Formula::parse(expr).unwrap())),
        });
    }
    let book = book::write(&Book {
        sheets: vec![data],
        ..Book::default()
    })
    .unwrap()
    .package;
    for rows in [true, false] {
        let mut edit = book.edit().unwrap();
        if rows {
            edit.delete_rows(0, 1, 1).unwrap();
        } else {
            edit.delete_columns(0, 1, 1).unwrap();
        }
        let commit = edit.commit().unwrap();
        let after = book.apply_semantic(commit.patch().semantic()).unwrap();
        let file = open_owner(&after.package().to_bytes().unwrap(), true);
        if rows {
            caches(&file, &["/Data/D3", "/Data/E3"], &[("/Data/F3", "2")]);
        } else {
            caches(&file, &["/Data/C4", "/Data/D4"], &[("/Data/E4", "2")]);
        }
        let restored = after
            .package()
            .apply_semantic(commit.patch().inverse().semantic())
            .unwrap();
        assert!(
            restored.package().cell_values().unwrap().workbook_stream()
                == book.cell_values().unwrap().workbook_stream()
        );
    }
}

#[test]
fn inserting_a_blank_line_preserves_the_shared_members_on_both_sides() {
    let members =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xls");
    let shared =
        include_bytes!("../../../../test-data/poi/test-data/spreadsheet/SharedFormulaTest.xls");
    for (bytes, kind, index, before, after, expected) in [
        (shared.as_slice(), "row", 4, "B5", "B6", "A$1*2"),
        (shared.as_slice(), "column", 4, "E12", "F12", "$A11*2"),
        (members.as_slice(), "row", 20, "D21", "D22", "ROW()*2"),
    ] {
        let book = open_owner(bytes, false);
        let mut add = BatchItem::new("add");
        add.parent = Some("/sheet[1]".into());
        add.kind = Some(kind.into());
        add.index = Some(index);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let change = book
                .batch([add.clone()], mode)
                .unwrap_or_else(|e| panic!("{kind} {index} {}", e.message()));
            let moved = reopen(change.file());
            let cell = |at| format!("/sheet[1]/{at}");
            assert_eq!(text(&moved, &cell(before)), "");
            assert_eq!(
                property(&moved, &cell(after), "formula").as_deref(),
                Some(expected)
            );
            if before == "D21" {
                assert_eq!(text(&moved, "/Sheet1/D20"), "40");
                assert_eq!(text(&moved, "/Sheet1/D22"), "");
            }
            let restored = moved
                .remove(format!("/sheet[1]/{kind}[{}]", index + 1).as_str())
                .unwrap();
            assert_eq!(
                property(&restored, &cell(before), "formula").as_deref(),
                Some(expected)
            );
            assert_eq!(
                change
                    .patch()
                    .inverse()
                    .apply(change.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
        }
    }
}
