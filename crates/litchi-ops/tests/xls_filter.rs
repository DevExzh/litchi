//! XLS worksheet filters share the item and sheet paths.
#![cfg(feature = "xls")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props, create, props};

const SHEET: &str = "/Sheet1";
const FILTER: &str = "/Sheet1/autofilter";

fn read(book: &File, path: &str, key: &str) -> String {
    book.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
        .unwrap_or_default()
}

fn sample() -> File {
    create(FileFormat::Xls)
        .unwrap()
        .edit(|e| {
            for (at, v) in [
                ("A1", "Item"),
                ("A2", "Red"),
                ("A3", "Blue"),
                ("A5", "Redwood"),
                ("B1", "Cost"),
            ] {
                e.set(&format!("/Sheet1/{at}"), props! {Key::wire("value")=>v})?;
            }
            for (row, v) in [(2, 8), (3, 24), (4, 20), (5, 8)] {
                e.set(&format!("/Sheet1/B{row}"), props! {Key::wire("value")=>v})?;
            }
            Ok(())
        })
        .unwrap()
        .file()
        .clone()
}
fn hidden(book: &File) -> Vec<usize> {
    (1..=5)
        .filter(|r| read(book, &format!("/Sheet1/row[{r}]"), "hidden") == "true")
        .collect()
}

#[test]
fn criteria_compose_round_trip_and_undo() {
    let base = sample();
    let sheet = base
        .set(SHEET, Props::from_wire([("autoFilter", "true")]))
        .unwrap();
    assert_eq!(read(&sheet, SHEET, "autoFilter"), "A1:B5");
    let before = sheet.to_bytes().unwrap();
    let commit = sheet
        .edit(|e| {
            e.set(
                FILTER,
                Props::from_wire([("criteria0.beginsWith", "RED"), ("criteria1.lte", "10")]),
            )
        })
        .unwrap();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    let book = commit.file();
    assert_eq!(hidden(book), [3, 4]);
    let bytes = book.to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let a = read(&reopened, FILTER, "criteria0");
    let b = read(&reopened, FILTER, "criteria1");
    assert_eq!(a, "equals=RED*");
    assert_eq!(b, "lte=10");
    for p in [
        [("criteria0", &a), ("criteria1", &b)],
        [("criteria1", &b), ("criteria0", &a)],
    ] {
        assert_eq!(
            reopened
                .set(FILTER, Props::from_wire(p))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    let dump = reopened.dump().unwrap();
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(read(replay.file(), FILTER, "criteria1"), b);
    assert_eq!(hidden(replay.file()), [3, 4]);
    assert!(hidden(&book.remove(FILTER).unwrap()).is_empty());
}

#[test]
fn text_number_blank_and_ranking_filters() {
    let base = sample();
    for (op, value, rows) in [
        ("0.equals", "Red", vec![3, 4, 5]),
        ("0.notEquals", "Red", vec![2, 4]),
        ("0.contains", "ed", vec![3, 4]),
        ("0.endsWith", "UE", vec![2, 4, 5]),
        ("0.blanks", "true", vec![2, 3, 5]),
        ("0.nonBlanks", "true", vec![4]),
        ("1.between", "10,20", vec![2, 3, 5]),
        ("1.notBetween", "10,20", vec![4]),
        ("1.top", "1", vec![2, 4, 5]),
        ("1.bottomPercent", "25", vec![3, 4]),
    ] {
        let book = base
            .add(
                SHEET,
                NewNode::wire("autofilter")
                    .prop(Key::wire(format!("criteria{op}")), value)
                    .prop(Key::wire("ref"), "A1:B5"),
            )
            .unwrap()
            .file;
        assert_eq!(hidden(&book), rows, "{op}");
        let dump = book.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(hidden(replay.file()), rows, "{op}");
    }
}

#[test]
fn filter_rejections_name_the_authored_key() {
    let base = sample()
        .set(SHEET, Props::from_wire([("autoFilter", "A1:B5")]))
        .unwrap();
    for (key, v, code) in [
        ("criteria1.top", "0", Code::InvalidValue),
        ("Criteria0.dynamic", "today", Code::UnsupportedProperty),
        ("criteria0.values", "Red,Blue", Code::UnsupportedProperty),
        ("criteria2.equals", "x", Code::InvalidValue),
    ] {
        let err = base
            .set(FILTER, Props::from_wire([(key, v), ("criteria1.gt", "10")]))
            .unwrap_err();
        assert_eq!(err.code(), code);
        assert_eq!(err.property_wire(), Some(key));
    }
}

#[test]
fn range_format_applies_to_each_target_even_if_the_first_already_matches() {
    let format = || {
        Props::from_wire([
            ("font.bold", "true"),
            ("fill", "#FFFF00"),
            ("numberformat", "0.00"),
            ("alignment.horizontal", "center"),
        ])
    };
    let book = sample().set("/Sheet1/B2", format()).unwrap();
    let changed = book.set("/Sheet1/B2:B4", format()).unwrap();
    for key in ["font.bold", "fill", "numberformat", "alignment.horizontal"] {
        let expected = read(&book, "/Sheet1/B2", key);
        assert!(!expected.is_empty(), "{key}");
        for cell in ["B2", "B3", "B4"] {
            assert_eq!(
                read(&changed, &format!("/Sheet1/{cell}"), key),
                expected,
                "{key}"
            );
        }
        assert_eq!(
            read(&changed, "/Sheet1/B5", key),
            read(&book, "/Sheet1/B5", key)
        );
    }
    assert_eq!(
        changed
            .set("/Sheet1/B2:B4", format())
            .unwrap()
            .to_bytes()
            .unwrap(),
        changed.to_bytes().unwrap()
    );
}

#[test]
fn sparse_filter_moves_the_row_blocks_once_and_leaves_neighbours_untouched() {
    let file = sample()
        .set("/Sheet1/B70", props! {Key::wire("value")=>33})
        .unwrap();
    let book = file
        .add(
            SHEET,
            NewNode::wire("autofilter")
                .prop(Key::wire("range"), "B1:B68")
                .prop(Key::wire("criteria0.nonBlanks"), true),
        )
        .unwrap()
        .file;
    assert_eq!(read(&book, "/Sheet1/row[67]", "hidden"), "true");
    assert_eq!(read(&book, "/Sheet1/B70", "display"), "33");
    let saved = book.to_bytes().unwrap();
    let book = litchi_ops::open_bytes(saved.clone()).unwrap();
    let changed = book
        .edit(|edit| {
            edit.set(FILTER, Props::from_wire([("criteria0.gt", "8")]))?;
            edit.set(FILTER, Props::from_wire([("criteria0.nonBlanks", "true")]))
        })
        .unwrap();
    assert_eq!(read(changed.file(), FILTER, "criteria0"), "nonBlanks=true");
    assert_eq!(read(changed.file(), "/Sheet1/row[2]", "hidden"), "");
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(book.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(read(replay.file(), "/Sheet1/row[67]", "hidden"), "true");
}

#[test]
fn sheet_filter_and_multiple_columns_resolve_against_the_whole_request() {
    for fields in [
        [("range", "A1:B5"), ("criteria1.gt", "10")],
        [("criteria1.gt", "10"), ("range", "A1:B5")],
    ] {
        let empty = sample()
            .set(SHEET, Props::from_wire([("autoFilter", "A1:A5")]))
            .unwrap();
        let edited = empty.set(FILTER, Props::from_wire(fields)).unwrap();
        assert_eq!(hidden(&edited), [2, 5]);
        assert_eq!(read(&edited, SHEET, "autoFilter"), "A1:B5");
        let cleared = edited
            .set(SHEET, Props::from_wire([("autoFilter", "false")]))
            .unwrap();
        assert_eq!(read(&cleared, SHEET, "autoFilter"), "");
        assert!(hidden(&cleared).is_empty());
    }
}
