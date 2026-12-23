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
                outline: 0,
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
                    value: Value::Text(RichText::plain(format!(
                        "{k}-{row}-{column}-{}",
                        "a".repeat(len)
                    ))),
                    formula: None,
                });
            }
        }
        book.sheets.push(sheet);
    }
    open_bytes(write(&book).unwrap().package.to_bytes().unwrap()).unwrap()
}

#[test]
fn custom_general_on_every_column_is_the_default() {
    let book = source(20, 256, 164, 3, 1, 10, false);
    let dump = book.dump().unwrap();
    assert!(
        !dump
            .items()
            .iter()
            .any(|item| item.path.as_deref().is_some_and(|p| p.contains("/col[")))
    );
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
    assert!(
        result.diagnostics().commits() <= 15,
        "{:?}",
        result.diagnostics()
    );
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
        assert!(
            replay.diagnostics().commits() <= 7,
            "{:?}",
            replay.diagnostics()
        );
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
