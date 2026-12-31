//! Sparse layout and text-heavy replay through the public XLS transaction API.

use super::property;
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, create, open_bytes, props};
use litchi_xls::writer::book::{Book, Cell, ColumnInfo, RichText, Sheet, Value, Xf, write};

fn source(
    sheets: usize,
    columns: u32,
    format: u16,
    rows: u32,
    cells: u32,
    len: usize,
    prefix: bool,
) -> File {
    text_book(
        sheets,
        columns,
        format,
        rows,
        cells,
        &"a".repeat(len),
        prefix,
        0,
    )
}

/// Column A has this outline level when a format is given.
#[allow(clippy::too_many_arguments)]
fn text_book(
    sheets: usize,
    columns: u32,
    format: u16,
    rows: u32,
    cells: u32,
    text: &str,
    prefix: bool,
    outline: u8,
) -> File {
    let mut book = Book::default();
    book.styles.number_formats.push((164, "General".into()));
    book.styles.cell_xfs.push(Xf {
        number_format: format,
        ..Default::default()
    });
    book.styles.cell_xfs[0].quote_prefix = prefix;
    for k in 1..=sheets {
        let mut sheet = Sheet::new(format!("Data{k}"));
        if columns > 0 {
            sheet.columns.push(ColumnInfo {
                first: 0,
                last: columns - 1,
                width: Some(15.),
                hidden: false,
                outline,
                collapsed: false,
                xf: Some(1),
            });
        }
        for row in 0..rows {
            for column in 0..cells {
                sheet.cells.push(Cell {
                    row,
                    column,
                    xf: 0,
                    value: Value::Text(RichText::plain(format!("{k}-{row}-{column}-{text}"))),
                    formula: None,
                });
            }
        }
        book.sheets.push(sheet);
    }
    open_bytes(write(&book).unwrap().package.to_bytes().unwrap()).unwrap()
}

/// Sheets of short texts, as this crate's own workbook writer stores them.
fn small(sheets: usize) -> File {
    create(FileFormat::Xls)
        .unwrap()
        .edit(|tx| {
            for sheet in 1..=sheets {
                if sheet > 1 {
                    tx.add("/", litchi_ops::NewNode::wire("sheet"))?;
                }
                for cell in ["A1", "B1", "A2", "B2", "A3", "A4"] {
                    let path = format!("/sheet[{sheet}]/{cell}");
                    tx.set(path.as_str(), props! {Key::wire("value")=>cell})?;
                }
            }
            Ok(())
        })
        .unwrap()
        .file()
        .clone()
}

/// How many edits the dump of `book` takes on a new workbook.
fn replay_commits(book: &File) -> usize {
    create(FileFormat::Xls)
        .unwrap()
        .batch(book.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap()
        .diagnostics()
        .commits()
}

#[test]
fn custom_general_on_every_column_is_the_default() {
    let book = source(20, 256, 164, 3, 1, 10, false);
    let dump = book.dump().unwrap();
    assert!(!dump.items().iter().any(|item| {
        item.props
            .as_ref()
            .is_some_and(|p| p.get(Key::wire("numberformat")).is_some())
    }));
    let result = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(result.file().text().unwrap(), book.text().unwrap());
}

#[test]
fn real_column_formats_and_widths_replay_once_per_sheet() {
    let book = source(3, 100, 49, 20, 20, 1000, false);
    let dump = book.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|item| item.path.as_deref().is_some_and(|p| p.contains("/col[")))
            .count(),
        300
    );
    let result = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let plain = source(3, 0, 0, 20, 20, 1000, false);
    assert_eq!(result.diagnostics().commits(), replay_commits(&plain) + 1);
    assert_eq!(result.file().text().unwrap(), book.text().unwrap());
    for sheet in 1..=3 {
        let path = format!("/Data{sheet}/col[CV]");
        assert_eq!(
            property(result.file(), &path, "numberformat").as_deref(),
            Some("@")
        );
        assert_eq!(
            property(result.file(), &path, "width").as_deref(),
            Some("15")
        );
    }
}

#[test]
fn wide_and_long_prefixes_never_serialize_text_into_the_format_patch() {
    for (rows, cols, len, last) in [(5, 200, 800, "GR5"), (3000, 1, 300, "A3000")] {
        let book = source(1, 0, 0, rows, cols, len, true);
        let dump = book.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let plain = source(1, 0, 0, rows, cols, len, false);
        assert_eq!(replay.diagnostics().commits(), replay_commits(&plain) + 1);
        assert_eq!(
            property(replay.file(), &format!("/Data1/{last}"), "quotePrefix").as_deref(),
            Some("true")
        );
        assert_eq!(replay.file().text().unwrap(), book.text().unwrap());
    }
}

#[test]
fn column_formats_share_one_snapshot_and_report_per_item_changes() {
    let base = create(FileFormat::Xls).unwrap();
    let change = |file: &File| {
        file.edit(|tx|{
        for (col,fmt) in [("B","0.00000"),("D","0.0000000"),("F","0.00000")]{
            tx.set(format!("/sheet[1]/col[{col}]").as_str(),props!{Key::wire("numberformat")=>fmt,Key::wire("width")=>17,Key::wire("outline")=>2})?;
        }
        Ok(())
    }).unwrap()
    };
    let first = change(&base);
    assert_eq!(first.diagnostics().commits(), 1);
    assert_eq!(
        first
            .patch()
            .inverse()
            .apply(first.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        base.to_bytes().unwrap()
    );
    assert_eq!(
        property(first.file(), "/sheet[1]/col[D]", "numberformat").as_deref(),
        Some("0.0000000")
    );
    assert_eq!(
        property(first.file(), "/sheet[1]/col[F]", "numberformat").as_deref(),
        Some("0.00000")
    );
    let same = change(first.file());
    assert_eq!(same.diagnostics().commits(), 0);
    assert_eq!(same.diagnostics().snapshot_bytes(), 0);
    assert_eq!(
        same.file().to_bytes().unwrap(),
        first.file().to_bytes().unwrap()
    );
}

#[test]
fn mixed_payload_and_format_diagnostics_are_order_independent() {
    let file = create(FileFormat::Xls).unwrap();
    for (last, props) in [
        (
            "quotePrefix",
            props! {Key::wire("value")=>5,Key::wire("quotePrefix")=>true},
        ),
        (
            "value",
            props! {Key::wire("quotePrefix")=>true,Key::wire("value")=>5},
        ),
    ] {
        let e = file.set("/sheet[1]/A1", props).unwrap_err();
        assert!(
            e.to_string().contains("formatting is set separately"),
            "{e}"
        );
        assert_eq!(e.property_wire(), Some(last));
    }
    let twice = file.set(
        "/sheet[1]/col[A]",
        props! {Key::wire("numfmt")=>"0",Key::wire("format")=>"@"},
    );
    let empty = file.set("/sheet[1]/col[A]", props! {Key::wire("numberformat")=>""});
    for e in [twice.unwrap_err(), empty.unwrap_err()] {
        assert_eq!(e.property_wire(), Some("numberformat"));
    }
    let e = file
        .set("/sheet[1]/A1", props! {Key::wire("merge")=>"A1:B2,B2:C3"})
        .unwrap_err();
    assert_eq!(e.property_wire(), Some("merge"));
}

#[test]
fn formats_prefixes_and_merges_of_all_sheets_share_one_edit() {
    let book = small(3);
    let original = book.to_bytes().unwrap();
    let changed = book
        .edit(|tx| {
            for sheet in 1..=3 {
                tx.set(
                    format!("/sheet[{sheet}]/col[A]").as_str(),
                    props! {Key::wire("numberformat")=>"@"},
                )?;
                tx.set(
                    format!("/sheet[{sheet}]/A1:A4").as_str(),
                    props! {Key::wire("quotePrefix")=>true},
                )?;
                tx.set(
                    format!("/sheet[{sheet}]").as_str(),
                    props! {Key::wire("merge")=>"A5:B6,D1:E1"},
                )?;
            }
            Ok(())
        })
        .unwrap();
    assert_eq!(changed.diagnostics().commits(), 1);
    for sheet in 1..=3 {
        for (path, key, value) in [
            ("col[A]", "numberformat", "@"),
            ("A4", "quotePrefix", "true"),
            ("A5", "merge", "A5:B6"),
            ("D1", "merge", "D1:E1"),
        ] {
            let path = format!("/sheet[{sheet}]/{path}");
            assert_eq!(
                property(changed.file(), &path, key).as_deref(),
                Some(value),
                "{path}"
            );
        }
    }
    let undone = changed.patch().inverse().apply(changed.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), original);
}

#[test]
fn a_second_change_of_one_target_sees_the_first() {
    let book = small(1);
    let changed = book
        .edit(|tx| {
            for on in [true, false, true] {
                tx.set("/sheet[1]/A1:B1", props! {Key::wire("merge")=>false})?;
                tx.set("/sheet[1]/A1:A2", props! {Key::wire("quotePrefix")=>on})?;
                let code = if on { "0.00" } else { "General" };
                tx.set("/sheet[1]/col[C]", props! {Key::wire("numberformat")=>code})?;
                tx.set("/sheet[1]/C1:D1", props! {Key::wire("merge")=>on})?;
            }
            Ok(())
        })
        .unwrap();
    for (path, key, value) in [
        ("/sheet[1]/A2", "quotePrefix", "true"),
        ("/sheet[1]/col[C]", "numberformat", "0.00"),
        ("/sheet[1]/C1", "merge", "C1:D1"),
    ] {
        assert_eq!(property(changed.file(), path, key).as_deref(), Some(value));
    }
}

#[test]
fn a_refused_merge_in_a_mixed_run_names_its_own_item() {
    let book = small(2);
    let bytes = book.to_bytes().unwrap();
    let items: Vec<litchi_ops::BatchItem<'_>> = [
        ("/sheet[1]/col[A]", "numberformat", "@"),
        ("/sheet[1]", "merge", "D1:E2"),
        ("/sheet[2]", "merge", "A1:B2"),
        ("/sheet[2]/col[A]", "numberformat", "@"),
    ]
    .map(|(path, key, value)| {
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(litchi_ops::Props::new().with(Key::wire(key), value));
        item
    })
    .into();
    let error = book.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(2), "{error}");
    assert_eq!(error.property_wire(), Some("merge"));
    assert_eq!(book.to_bytes().unwrap(), bytes);
}

#[test]
fn a_mixed_run_formats_cells_of_legacy_index_layouts() {
    let book = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/1900DateWindowing.xls"
    ))
    .unwrap();
    let changed = book
        .edit(|tx| {
            tx.set("/sheet[1]/A1", props! {Key::wire("quotePrefix")=>true})?;
            tx.set("/sheet[1]/Y1:Z1", props! {Key::wire("merge")=>true})?;
            Ok(())
        })
        .unwrap();
    for (path, key, value) in [
        ("/sheet[1]/A1", "quotePrefix", "true"),
        ("/sheet[1]/Y1", "merge", "Y1:Z1"),
    ] {
        assert_eq!(property(changed.file(), path, key).as_deref(), Some(value));
    }
    let undone = changed.patch().inverse().apply(changed.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), book.to_bytes().unwrap());
}

#[test]
fn a_dump_near_the_history_limit_keeps_the_values_and_drops_formats() {
    // Fourteen sheets of about 400 KB leave no room for one more edit.
    let book = source(14, 3, 49, 10, 5, 8000, true);
    let dump = book.dump().unwrap();
    let formats = |item: &litchi_ops::BatchItem<'_>| {
        item.props.as_ref().is_some_and(|props| {
            ["numberformat", "quotePrefix"]
                .iter()
                .any(|key| props.get(Key::wire(*key)).is_some())
        })
    };
    assert!(!dump.items().iter().any(formats));
    let skipped = dump
        .warnings()
        .iter()
        .filter(|warning| warning.to_string().contains("column number formats"))
        .count();
    assert_eq!(skipped, 14);
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().text().unwrap(), book.text().unwrap());
}

#[test]
fn a_dump_with_many_escaped_characters_stays_within_the_history_limit() {
    // A patch stores each of these characters as two bytes, so the replay
    // costs far more than the length of the texts.
    let text = "\"\\".repeat(500);
    let book = text_book(1, 4, 49, 160, 50, &text, true, 2);
    let dump = book.dump().unwrap();
    let keys = |path: &str| -> Vec<String> {
        let item = dump
            .items()
            .iter()
            .find(|item| item.path.as_deref() == Some(path))
            .unwrap_or_else(|| panic!("no item for {path}"));
        let props = item.props.as_ref().unwrap();
        props
            .iter()
            .map(|(key, _)| key.as_str().to_owned())
            .collect()
    };
    // The format is dropped, and the layout stays before the cells.
    assert_eq!(keys("/sheet[1]/col[A]"), ["outlineLevel", "width"]);
    let at = |path: &str| {
        let found = |item: &litchi_ops::BatchItem<'_>| item.path.as_deref() == Some(path);
        dump.items().iter().position(found).unwrap()
    };
    assert!(at("/sheet[1]/col[A]") < at("/sheet[1]/A1"));
    let warnings: Vec<_> = dump.warnings().iter().map(ToString::to_string).collect();
    let expected = "XLS column number formats, quote prefixes at the replay history limit";
    assert!(
        warnings.iter().any(|text| text.contains(expected)),
        "{warnings:?}"
    );
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().text().unwrap(), book.text().unwrap());
    assert_eq!(
        property(replay.file(), "/sheet[1]/col[A]", "outlineLevel").as_deref(),
        Some("2")
    );
}
