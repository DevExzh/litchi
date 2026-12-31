//! Unified XLS row and column layout reads and writes through the public
//! [`File`] API on both owner routes.
#![cfg(feature = "xls")]

use std::ops::Deref;

use litchi_ops::{Code, File, OpenOptions, SourceMode, props};
use litchi_xls::writer::{Column, Row};

#[path = "xls_unified_layout/merges.rs"]
mod merges;

#[path = "xls_unified_layout/cells.rs"]
mod cells;
#[path = "xls_unified_layout/dropdown.rs"]
mod dropdown;
#[path = "xls_unified_layout/format.rs"]
mod format;
#[path = "xls_unified_layout/insertion.rs"]
mod insertion;
#[path = "xls_unified_layout/item_limit.rs"]
mod item_limit;
#[path = "xls_unified_layout/names.rs"]
mod names;
#[path = "xls_unified_layout/replay.rs"]
mod replay;
#[path = "xls_unified_layout/width.rs"]
mod width;

fn fixture() -> Vec<u8> {
    let mut builder = litchi_xls::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.write_number(data, 0, 0, 1.0).unwrap();
    builder.write_string(data, 2, 1, "two").unwrap();
    builder
        .set_row_height(data, Row::new(2).unwrap(), 30.0)
        .unwrap();
    builder
        .set_column_width(data, Column::new(1).unwrap(), 20.0)
        .unwrap();
    builder.hide_column(data, Column::new(4).unwrap()).unwrap();
    builder.build().unwrap().to_bytes().unwrap()
}

struct Owner {
    file: File,
    _guard: Option<tempfile::TempDir>,
}

impl Deref for Owner {
    type Target = File;

    fn deref(&self) -> &File {
        &self.file
    }
}

fn open_owner(bytes: &[u8], eager: bool) -> Owner {
    if eager {
        return Owner {
            file: litchi_ops::open_bytes_with(
                bytes.to_vec(),
                &OpenOptions::new().source_mode(SourceMode::Eager),
            )
            .unwrap(),
            _guard: None,
        };
    }
    let guard = tempfile::tempdir().unwrap();
    let path = guard.path().join("source.xls");
    std::fs::write(&path, bytes).unwrap();
    Owner {
        file: litchi_ops::open_with(&path, &OpenOptions::new().source_mode(SourceMode::Auto))
            .unwrap(),
        _guard: Some(guard),
    }
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

#[test]
fn layout_reads_on_both_routes() {
    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        assert_eq!(
            property(&owner, "/Data/row[3]", "height").as_deref(),
            Some("30pt")
        );
        assert_eq!(
            property(&owner, "/Data/row[3]", "customHeight").as_deref(),
            Some("true")
        );
        assert_eq!(property(&owner, "/Data/row[3]", "hidden"), None);
        assert_eq!(
            property(&owner, "/Data/col[B]", "width").as_deref(),
            Some("20")
        );
        assert_eq!(
            property(&owner, "/Data/col[E]", "hidden").as_deref(),
            Some("true")
        );
        assert_eq!(property(&owner, "/Data/col[C]", "width"), None);
    }
}

#[test]
fn row_and_column_layout_writes_round_trip() {
    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let written = owner
            .set(
                "/Data/row[1]",
                props! { litchi_ops::Key::wire("height") => "24pt" },
            )
            .unwrap()
            .set(
                "/Data/row[10]",
                props! { litchi_ops::Key::wire("hidden") => true },
            )
            .unwrap()
            .set(
                "/Data/col[C]",
                props! { litchi_ops::Key::wire("width") => 12.5 },
            )
            .unwrap()
            .set(
                "/Data/col[E]",
                props! { litchi_ops::Key::wire("hidden") => false },
            )
            .unwrap();
        let reopened = litchi_ops::open_bytes(written.to_bytes().unwrap()).unwrap();
        for file in [&written, &reopened] {
            assert_eq!(
                property(file, "/Data/row[1]", "height").as_deref(),
                Some("24pt")
            );
            assert_eq!(
                property(file, "/Data/row[1]", "customHeight").as_deref(),
                Some("true")
            );
            assert_eq!(
                property(file, "/Data/row[10]", "hidden").as_deref(),
                Some("true")
            );
            assert_eq!(
                property(file, "/Data/col[C]", "width").as_deref(),
                Some("12.5")
            );
            assert_eq!(
                property(file, "/Data/col[C]", "customWidth").as_deref(),
                Some("true")
            );
            assert_eq!(property(file, "/Data/col[E]", "hidden"), None);
            assert_eq!(
                property(file, "/Data/col[B]", "width").as_deref(),
                Some("20")
            );
        }
        assert_eq!(owner.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn layout_transactions_invert_exactly() {
    let bytes = fixture();
    let owner = open_owner(&bytes, true);
    let commit = owner
        .edit(|tx| {
            tx.set("/Data/A1", props! { litchi_ops::Key::wire("value") => 5 })?;
            tx.set(
                "/Data/row[1]",
                props! { litchi_ops::Key::wire("height") => "40pt", litchi_ops::Key::wire("hidden") => true },
            )?;
            tx.set("/Data/col[A]", props! { litchi_ops::Key::wire("width") => 30 })?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert_eq!(
        property(commit.file(), "/Data/row[1]", "hidden").as_deref(),
        Some("true")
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
    // Empty property sets are exact no-ops.
    let same = owner.set("/Data/row[2]", props! {}).unwrap();
    assert_eq!(same.to_bytes().unwrap(), bytes);
}

#[test]
fn invalid_layout_values_are_typed_and_atomic() {
    let bytes = fixture();
    let owner = open_owner(&bytes, true);
    for (path, properties) in [
        (
            "/Data/row[1]",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("height") => "0pt" })
                .unwrap(),
        ),
        (
            "/Data/row[1]",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("height") => "500pt" })
                .unwrap(),
        ),
        (
            "/Data/col[A]",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("width") => 300 })
                .unwrap(),
        ),
        (
            "/Data/col[A]",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("outline") => 8 })
                .unwrap(),
        ),
    ] {
        let error = owner.set(path, properties).unwrap_err();
        assert_ne!(error.code(), Code::InternalError, "{path}: {error}");
        assert!(
            matches!(
                error.code(),
                Code::InvalidValue | Code::OutOfRange | Code::UnsupportedProperty
            ),
            "{path}: {error}"
        );
    }
    assert_eq!(owner.to_bytes().unwrap(), bytes);
}

/// A layout write to a row or column named by its number
/// resolves the coordinates without materializing the worksheet grid. The
/// published bytes are still exactly the native edit's on both owner
/// routes, and `last()` selectors, which do read the grid, still resolve.
#[test]
fn layout_path_writes_publish_the_native_edit_bytes() {
    let bytes = fixture();
    let native = |edit: &dyn Fn(&mut litchi_xls::Edit)| {
        let package = litchi_xls::Package::from_bytes(&bytes).unwrap();
        let mut native = package.edit().unwrap();
        edit(&mut native);
        native.commit().unwrap().into_package().to_bytes().unwrap()
    };
    let row = native(&|edit| edit.set_row_height("Data", 0, 480).unwrap());
    let column = native(&|edit| edit.set_column_width("Data", 2, 3200).unwrap());
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let written = owner
            .set(
                "/Data/row[1]",
                props! { litchi_ops::Key::wire("height") => "24pt" },
            )
            .unwrap();
        assert_eq!(written.to_bytes().unwrap(), row, "eager={eager}");
        let written = owner
            .set(
                "/Data/col[C]",
                props! { litchi_ops::Key::wire("width") => 12.5 },
            )
            .unwrap();
        assert_eq!(written.to_bytes().unwrap(), column, "eager={eager}");
        let last = owner
            .set(
                "/Data/row[last()]",
                props! { litchi_ops::Key::wire("height") => "24pt" },
            )
            .unwrap();
        assert_eq!(
            property(&last, "/Data/row[3]", "height").as_deref(),
            Some("24pt"),
            "eager={eager}"
        );
        assert_eq!(owner.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn outline_markers_clear_independently_and_replay_without_cells() {
    use litchi_core::FileFormat;
    use litchi_ops::{BatchMode, Key, PropValue, create};
    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let mut file = owner
            .set(
                "/Data/row[9]",
                props! { Key::wire("outline") => 0, Key::wire("collapsed") => false },
            )
            .unwrap();
        assert_eq!(file.to_bytes().unwrap(), bytes);
        for path in ["/Data/row[9]", "/Data/col[C]"] {
            let commit = file
                .edit(|tx| {
                    tx.set(
                        path,
                        props! {
                            Key::wire("group") => 3,
                            Key::wire("collapsed") => true,
                            Key::wire("hidden") => true
                        },
                    )?;
                    Ok::<_, litchi_ops::Error>(())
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
                file.to_bytes().unwrap()
            );
            file = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
            let same = file
                .set(path, props! { Key::wire("outlineLevel") => 3 })
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
            let cleared = file
                .set(path, props! { Key::wire("outline") => PropValue::Null })
                .unwrap();
            assert_eq!(property(&cleared, path, "outlineLevel"), None);
            assert_eq!(
                property(&cleared, path, "collapsed").as_deref(),
                Some("true")
            );
            let shown = cleared
                .set(path, props! { Key::wire("collapsed") => PropValue::Null })
                .unwrap();
            assert_eq!(property(&shown, path, "collapsed"), None);
            assert_eq!(property(&shown, path, "hidden").as_deref(), Some("true"));
            assert_eq!(
                file.set(
                    path,
                    props! {Key::wire("outline") => 3, Key::wire("outlineLevel") => 4}
                )
                .unwrap_err()
                .code(),
                Code::InvalidArgument
            );
        }
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for path in ["/Data/row[9]", "/Data/col[C]"] {
            for book in [&file, replay.file()] {
                assert_eq!(property(book, path, "outlineLevel").as_deref(), Some("3"));
                assert_eq!(property(book, path, "collapsed").as_deref(), Some("true"));
                assert_eq!(property(book, path, "hidden").as_deref(), Some("true"));
            }
        }
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    }
}

#[test]
fn new_outlined_rows_replay_in_one_layout_run_before_values() {
    use litchi_ops::{BatchMode, Key, create};
    let book = create(litchi_core::FileFormat::Xls).unwrap();
    let populated = book
        .edit(|tx| {
            for i in 1..=3000 {
                tx.set(
                    format!("/sheet[1]/row[{i}]").as_str(),
                    props! {
                        Key::wire("outline") => 1,
                        Key::wire("hidden") => true
                    },
                )?;
            }
            for i in 1..=3000 {
                tx.set(
                    format!("/sheet[1]/A{i}").as_str(),
                    props! { Key::wire("value") => i },
                )?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert_eq!(populated.diagnostics().commits(), 2);
    let dump = populated.file().dump().unwrap();
    let replay = book.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    assert_eq!(
        property(replay.file(), "/sheet[1]/row[3000]", "outlineLevel").as_deref(),
        Some("1")
    );
}

#[test]
fn autofit_estimates_unicode_lines_and_preserves_the_outline() {
    use litchi_ops::keys;
    let path = "/Data/col[B]";
    for eager in [false, true] {
        let owner = open_owner(&fixture(), eager);
        let file = owner
            .set("/Data/B1", props! { keys::cell::VALUE => "short\n界Aﾊ☕" })
            .unwrap();
        let assignments = || props! {keys::column::AUTOFIT => true, keys::column::OUTLINE => 2};
        let commit = file.edit(|tx| tx.set(path, assignments())).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let fitted = open_owner(&bytes, eager);
        assert_eq!(property(&fitted, path, "width").as_deref(), Some("8"));
        assert_eq!(
            property(&fitted, path, "outlineLevel").as_deref(),
            Some("2")
        );
        assert_eq!(
            fitted.set(path, assignments()).unwrap().to_bytes().unwrap(),
            bytes
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let fit_flag = |file: &File| {
            let book = litchi_xls::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
            book.reader_ref()
                .unwrap()
                .xls_worksheet(0)
                .unwrap()
                .column_layout(1)
                .unwrap()
                .is_best_fit()
        };
        assert!(fit_flag(&fitted));
        let fixed = fitted
            .set(path, props! {keys::column::AUTOFIT => false})
            .unwrap();
        assert!(!fit_flag(&fixed));
        assert_eq!(property(&fixed, path, "width").as_deref(), Some("8"));
        assert_eq!(
            file.set(
                path,
                props! {keys::column::AUTOFIT => true, keys::column::WIDTH => 10.0}
            )
            .unwrap_err()
            .code(),
            Code::InvalidArgument
        );
        let wide = fixed
            .set("/Data/B1", props! { keys::cell::VALUE => "界".repeat(150) })
            .unwrap()
            .set(path, assignments())
            .unwrap();
        assert_eq!(property(&wide, path, "width").as_deref(), Some("255"));
    }
}

#[test]
fn protected_sheet_refuses_outline_and_autofit_writes() {
    use litchi_ops::{Key, keys};
    let book = open_owner(&fixture(), true)
        .set("/Data", props! { Key::wire("protect") => true })
        .unwrap();
    let bytes = book.to_bytes().unwrap();
    let row = book
        .set("/sheet[1]/row[7]", props! {keys::row::OUTLINE => 2})
        .unwrap_err();
    assert_eq!(row.code(), Code::DocumentProtected, "{row}");
    let column = book
        .set("/sheet[1]/col[B]", props! {keys::column::AUTOFIT => true})
        .unwrap_err();
    assert_eq!(column.code(), Code::DocumentProtected, "{column}");
    assert_eq!(book.to_bytes().unwrap(), bytes);
}

#[test]
fn named_and_positional_rows_share_a_run_and_report_changes_per_row() {
    use litchi_ops::{BatchItem, BatchMode, ItemResult, Key, Props};
    for eager in [false, true] {
        let bytes = fixture();
        let owner = open_owner(&bytes, eager);
        let items = [
            ("/Data/row[3]", "30pt"),
            ("/sheet[1]/row[1]", "22pt"),
            ("/Data/row[4]", "20pt"),
        ]
        .map(|(path, height)| {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::new().with(Key::wire("height"), height));
            item
        });
        let commit = owner.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(commit.diagnostics().commits(), 1);
        let changes: Vec<_> = commit
            .value()
            .iter()
            .map(|item| match item {
                ItemResult::Applied(applied) => applied.changed,
                other => panic!("unexpected result: {other:?}"),
            })
            .collect();
        assert_eq!(changes, [false, true, true]);
        let repeated = commit.file().batch(&items, BatchMode::Atomic).unwrap();
        assert!(!repeated.diagnostics().changed());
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
fn empty_row_heights_yield_to_values_and_outlines_at_the_replay_limit() {
    use litchi_core::FileFormat;
    use litchi_ops::{BatchMode, create};
    use litchi_xls::writer::book::{Book, Cell, RowInfo, Sheet, Value, write};

    let mut sheet = Sheet::new("Data");
    sheet.default_row_height = Some(320);
    sheet.cells.push(Cell {
        row: 0,
        column: 0,
        xf: 0,
        value: Value::Number(12.0),
        formula: None,
    });
    sheet.rows = (1..=11000).map(|r| (r, RowInfo::default())).collect();
    // The middle case fits on its own but would displace the other items.
    for custom_rows in [0, 9999, 11000] {
        for row in sheet.rows.values_mut().take(custom_rows) {
            row.height = Some(400);
        }
        sheet.rows.get_mut(&1).unwrap().hidden = true;
        sheet.rows.get_mut(&1).unwrap().outline = 2;
        sheet.rows.get_mut(&11000).unwrap().collapsed = true;
        let book = Book {
            sheets: vec![sheet.clone()],
            ..Book::default()
        };
        let file =
            litchi_ops::open_bytes(write(&book).unwrap().package.to_bytes().unwrap()).unwrap();
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.warnings().len(),
            usize::from(custom_rows != 0),
            "{:?}",
            dump.warnings()
        );
        if custom_rows != 0 {
            assert!(dump.warnings()[0].to_string().contains("/sheet[1]"));
        }
        assert_eq!(dump.items().len(), 6);
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let file = replay.file();
        assert_eq!(
            file.get("/Data/A1")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("12")
        );
        assert_eq!(
            property(file, "/Data/row[2]", "outlineLevel").as_deref(),
            Some("2")
        );
        assert_eq!(
            property(file, "/Data/row[2]", "hidden").as_deref(),
            Some("true")
        );
        assert_eq!(
            property(file, "/Data/row[11001]", "collapsed").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn column_widths_and_visibility_precede_sheet_protection() {
    let owner = open_owner(&fixture(), false);
    let book = owner
        .set("/Data", props! {litchi_ops::Key::wire("protect")=>true})
        .unwrap();
    let dump = book.dump().unwrap();
    let at = |key| {
        dump.items()
            .iter()
            .position(|item| {
                item.props
                    .as_ref()
                    .is_some_and(|p| p.get(litchi_ops::Key::wire(key)).is_some())
            })
            .unwrap()
    };
    assert!(at("width") < at("protect"));
    assert!(at("hidden") < at("protect"));
    litchi_ops::create(litchi_core::FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .unwrap();
}

#[test]
fn autofit_uses_displayed_dates_and_percentages() {
    use litchi_core::FileFormat;
    use litchi_ops::{Key, create};
    for format in [
        FileFormat::Xls,
        #[cfg(feature = "xlsb")]
        FileFormat::Xlsb,
    ] {
        for (number, code, expected) in [(45292.0, "yyyy-mm-dd", "12"), (0.5, "0.00%", "8")] {
            let book = create(format)
                .unwrap()
                .set("/Sheet1/A1", props! {Key::wire("value") => number})
                .unwrap()
                .set("/Sheet1/A1", props! {Key::wire("numberformat") => code})
                .unwrap();
            for eager in [false, true] {
                let file = open_owner(&book.to_bytes().unwrap(), eager);
                let fitted = file
                    .set("/Sheet1/col[A]", props! { Key::wire("autofit") => true })
                    .unwrap();
                assert_eq!(
                    property(&fitted, "/Sheet1/col[A]", "width").as_deref(),
                    Some(expected),
                    "{format:?} {code}"
                );
            }
        }
    }
}
