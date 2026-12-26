//! What an XLS filter does to the rows, and what a dump restores of it.
#![cfg(feature = "xls")]

use litchi_core::FileFormat;
use litchi_ops::batch::{ItemResult, Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, Props, create, props};

const FILTER: &str = "/sheet[1]/autofilter";
const SHEET: &str = "/sheet[1]";

fn fixture() -> File {
    litchi_ops::open(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/biff8/filter-criteria.xls"),
    )
    .unwrap()
}

/// A header and one cell per value in column A.
fn sheet(values: &[Props<'static>]) -> File {
    create(FileFormat::Xls)
        .unwrap()
        .edit(|e| {
            e.set("/Sheet1/A1", props! {Key::wire("value") => "Head"})?;
            for (i, value) in values.iter().enumerate() {
                if !value.is_empty() {
                    e.set(&format!("/Sheet1/A{}", i + 2), value.clone())?;
                }
            }
            Ok(())
        })
        .unwrap()
        .file()
        .clone()
}

fn value(v: impl Into<litchi_ops::PropValue<'static>>) -> Props<'static> {
    Props::new().with(Key::wire("value"), v)
}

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

fn hidden(book: &File, rows: usize) -> Vec<usize> {
    (1..=rows)
        .filter(|r| {
            book.get(&format!("/sheet[1]/row[{r}]")).is_ok()
                && read(book, &format!("/sheet[1]/row[{r}]"), "hidden") == "true"
        })
        .collect()
}

fn replay(book: &File) -> File {
    let dump = book.dump().unwrap();
    create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .file()
        .clone()
}

fn item(command: &'static str, path: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new(command);
    if command == "add" {
        item.parent = Some(path.into());
        item.kind = Some("autofilter".into());
    } else {
        item.path = Some(path.into());
    }
    item.props = Some(props);
    item
}

fn warnings(result: &ItemResult) -> &[litchi_ops::Error] {
    match result {
        ItemResult::Applied(applied) => &applied.warnings,
        other => panic!("{other:?}"),
    }
}

#[test]
fn a_replay_shows_the_rows_of_the_file_and_not_what_the_criteria_select() {
    let book = fixture();
    assert_eq!(hidden(&book, 10), [3, 5, 7, 8, 9, 10]);
    let criteria = ["criteria0", "criteria1", "criteria2"].map(|k| read(&book, FILTER, k));
    assert_eq!(
        criteria,
        ["equals=*West*", "gte=10", "lt=70"].map(String::from)
    );
    // Column C holds formulas, which a replay stores without a result.
    let again = replay(&book);
    assert_eq!(hidden(&again, 10), [3, 5, 7, 8, 9, 10]);
    for (key, value) in ["criteria0", "criteria1", "criteria2"].iter().zip(criteria) {
        assert_eq!(read(&again, FILTER, key), value);
    }

    // Applying the filter again judges every row.
    let applied = book
        .set(FILTER, props! {Key::wire("reapply") => true})
        .unwrap();
    assert_eq!(hidden(&applied, 10), [3, 4, 5, 7, 8, 9]);
    assert_eq!(hidden(&replay(&applied), 10), [3, 4, 5, 7, 8, 9]);
}

#[test]
fn setting_what_a_read_reports_changes_no_byte() {
    let book = fixture();
    let bytes = book.to_bytes().unwrap();
    for (key, value) in [
        ("criteria0", read(&book, FILTER, "criteria0")),
        ("criteria0.contains", "West".into()),
        ("criteria1.gte", "10".into()),
        ("range", read(&book, FILTER, "range")),
        ("criteria2.blanks", "false".into()),
        ("reapply", "false".into()),
    ] {
        let same = book.set(FILTER, Props::from_wire([(key, value)])).unwrap();
        assert_eq!(same.to_bytes().unwrap(), bytes, "{key}");
    }
    // Equal is judged against what the batch has staged.
    let commit = book
        .edit(|e| {
            e.set(FILTER, Props::from_wire([("criteria1.gte", "20")]))?;
            e.set(FILTER, Props::from_wire([("criteria1.gte", "10")]))
        })
        .unwrap();
    assert_eq!(read(commit.file(), FILTER, "criteria1"), "gte=10");
    assert_eq!(hidden(commit.file(), 10), [3, 4, 5, 7, 8, 9]);
}

#[test]
fn a_formula_without_a_result_leaves_its_row_alone_and_says_so() {
    let formula = |f: &'static str| Props::new().with(Key::wire("formula"), f);
    let book = sheet(&[value(1), formula("A2*2"), formula("A2*9"), value(9)]);
    let add = Props::from_wire([("range", "A1:A5"), ("criteria0.gt", "4")]);
    for unsupported in [Unsupported::Refuse, Unsupported::Warn] {
        let options = Options::new().unsupported(unsupported);
        let commit = book
            .batch_with(&[item("add", SHEET, add.clone())], &options)
            .unwrap();
        assert_eq!(hidden(commit.file(), 5), [2]);
        let warnings = warnings(&commit.value()[0]);
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].message().contains("left 2 rows"));
        assert!(warnings[0].message().contains("ranking"));
    }
    // Leaving the rows alone needs no result.
    let quiet = item("add", SHEET, add.with(Key::wire("reapply"), false));
    let commit = book.batch(&[quiet], BatchMode::Atomic).unwrap();
    assert!(warnings(&commit.value()[0]).is_empty());
    assert!(hidden(commit.file(), 5).is_empty());
}

#[test]
fn a_criterion_can_be_cleared_alone() {
    let book = fixture();
    let one = book
        .set(
            FILTER,
            Props::from_wire([("criteria0", ""), ("criteria2", "none")]),
        )
        .unwrap();
    assert_eq!(read(&one, FILTER, "criteria0"), "");
    assert_eq!(read(&one, FILTER, "criteria1"), "gte=10");
    assert_eq!(hidden(&one, 10), [4, 7, 8]);
    let none = one
        .set(FILTER, Props::from_wire([("criteria1", "")]))
        .unwrap();
    assert!(hidden(&none, 10).is_empty());
    assert_eq!(read(&none, FILTER, "range"), "A1:C10");
}

#[test]
fn refusals_say_what_is_wrong_and_let_the_other_keys_through() {
    let book = fixture();
    let locked = book
        .set(SHEET, props! {Key::wire("protect") => true})
        .unwrap();
    let cases = [
        (&locked, FILTER, ("Criteria0.equals", "b"), "protected"),
        (&locked, FILTER, ("range", "A1:C8"), "protected"),
        (&locked, FILTER, ("reapply", "true"), "protected"),
        (&locked, SHEET, ("AutoFilter", "false"), "protected"),
        (&book, FILTER, ("range", "A1:B10"), "criteria2"),
        (&book, SHEET, ("autoFilter", "A1:C8"), "autofilter node"),
        (
            &book,
            FILTER,
            ("criteria0.dynamic", "today"),
            "classic XLS filter",
        ),
    ];
    for (file, path, (key, value), text) in cases {
        let error = file
            .set(path, Props::from_wire([(key, value)]))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key}={value}");
        assert_eq!(error.property_wire(), Some(key));
        assert!(error.message().contains(text), "{}", error.message());

        // A second, valid key: nothing to change on the filter, or a zoom.
        let other = if path == SHEET {
            ("zoom", "120")
        } else {
            ("criteria1.gte", "10")
        };
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let commit = file
                .batch_with(
                    &[item("set", path, Props::from_wire([(key, value), other]))],
                    &options,
                )
                .unwrap();
            let warnings = warnings(&commit.value()[0]);
            assert_eq!(warnings.len(), 1, "{key}");
            assert_eq!(warnings[0].property_wire(), Some(key));
            if path == SHEET {
                assert_eq!(read(commit.file(), SHEET, "zoom"), "120");
            }
        }
    }
    let error = book
        .set(FILTER, Props::from_wire([("criteria3.gt", "1")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert!(error.message().contains("3 columns"));
    // Removing the protection and the filter works in either order.
    for keys in [["protect", "autoFilter"], ["autoFilter", "protect"]] {
        let open = locked
            .set(SHEET, Props::from_wire(keys.map(|k| (k, "false"))))
            .unwrap();
        assert_eq!(read(&open, SHEET, "autoFilter"), "");
    }
}

#[test]
fn a_range_past_the_data_that_cannot_be_filtered_says_where_to_end_it() {
    let path = "../../test-data/govdocs1/xls/510875.xls";
    let book =
        litchi_ops::open(std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(path)).unwrap();
    let add = |range: &'static str| {
        let props = Props::from_wire([("range", range), ("criteria0.contains", "zzz")]);
        book.apply(item("add", SHEET, props))
    };
    let error = add("A1:C40").unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert!(error.message().contains("last row with data"), "{error}");
    add("A1:C36").unwrap();
}
