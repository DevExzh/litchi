//! XLSB table parts, column captions and physical header cells.

use super::*;
use litchi_ops::{Key, Props};

fn cell(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

const TABLE: &str = "/Sheet1/table[1]";

#[test]
fn add_and_equal_set_publish_one_reversible_table() {
    let file = workbook()
        .set("/Sheet1/D1", props! {Key::wire("value")=>"untouched"})
        .unwrap();
    let commit = file
        .edit(|tx| {
            tx.add(
                "/Sheet1",
                NewNode::wire("listobject")
                    .prop(Key::wire("range"), "A1:C6")
                    .prop(Key::wire("name"), "Sales")
                    .prop(Key::wire("displayName"), "Sales")
                    .prop(Key::wire("columns"), "Item,Qty,Cost")
                    .prop(Key::wire("totalRow"), true)
                    .prop(Key::wire("showColumnStripes"), true)
                    .prop(Key::wire("showRowStripes"), false)
                    .prop(Key::wire("showFirstColumn"), true)
                    .prop(Key::wire("showLastColumn"), true)
                    .prop(Key::wire("style"), "TableStyleDark3"),
            )?;
            tx.set(
                TABLE,
                props! {Key::wire("columns")=>"Item,Qty,Cost",Key::wire("showTotals")=>true},
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert!(commit.diagnostics().changed());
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
    for eager in [true, false] {
        let file = reopen(commit.file(), eager);
        for (key, value) in [
            ("name", "Sales"),
            ("displayName", "Sales"),
            ("ref", "A1:C6"),
            ("columns", "Item,Qty,Cost"),
            ("style", "TableStyleDark3"),
            ("firstCol", "true"),
            ("lastCol", "true"),
            ("bandedCols", "true"),
            ("bandedRows", "false"),
            ("totalRow", "true"),
        ] {
            assert_eq!(prop(&file, TABLE, key).as_deref(), Some(value), "{key}");
        }
        assert_eq!(cell(&file, "/Sheet1/B1"), "Qty");
        assert_eq!(cell(&file, "/Sheet1/D1"), "untouched");
        let mut props = Props::new();
        for p in file.get(TABLE).unwrap().view().format().unwrap() {
            props.push(Key::wire(p.key()), p.value().to_string());
        }
        assert_eq!(
            file.set(TABLE, props).unwrap().to_bytes().unwrap(),
            file.to_bytes().unwrap()
        );
        let second = file
            .add(
                "/Sheet1",
                NewNode::wire("table").prop(Key::wire("ref"), "D1:D5"),
            )
            .unwrap();
        assert_eq!(
            prop(&second.file, "/Sheet1/table[2]", "columns").unwrap(),
            "untouched"
        );
        for mode in [false, true] {
            let two = reopen(&second.file, mode);
            assert_eq!(prop(&two, TABLE, "ref").unwrap(), "A1:C6");
            assert_eq!(prop(&two, "/Sheet1/table[2]", "ref").unwrap(), "D1:D5");
        }
        let warnings = second.file.dump().unwrap();
        assert_eq!(
            warnings
                .warnings()
                .iter()
                .filter(|w| w.message().contains("XLSB tables"))
                .count(),
            1
        );
        let first = second
            .file
            .set(
                TABLE,
                props! {
                    Key::wire("displayName") => "NewSales",
                    Key::wire("columns") => "Product,Count,Price"
                },
            )
            .unwrap();
        assert_eq!(
            prop(&first, "/table[@name=NewSales]", "name").unwrap(),
            "NewSales"
        );
        assert_eq!(cell(&first, "/Sheet1/B1"), "Count");
        assert_eq!(
            prop(&first, "/Sheet1/table[2]", "columns").unwrap(),
            "untouched"
        );
    }
}

#[test]
fn enabling_headers_uses_explicit_columns_in_both_orders() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("ref"), "B2:C5")
                .prop(Key::wire("columns"), "One,Two")
                .prop(Key::wire("headerRow"), false),
        )
        .unwrap()
        .file;
    for props in [
        props! {Key::wire("columns")=>"One,Two",Key::wire("headerRow")=>true},
        props! {Key::wire("headerRow")=>true,Key::wire("columns")=>"One,Two"},
    ] {
        let edited = file.set(TABLE, props.clone()).unwrap();
        assert_eq!(cell(&edited, "/Sheet1/B2"), "One");
        assert_eq!(cell(&edited, "/Sheet1/C2"), "Two");
        assert_eq!(
            edited.to_bytes().unwrap(),
            edited.set(TABLE, props).unwrap().to_bytes().unwrap()
        );
    }
    for props in [
        props! {Key::wire("ref")=>"B2:C5",Key::wire("range")=>"C2:D4"},
        props! {Key::wire("showRowStripes")=>true,Key::wire("bandedRows")=>false},
    ] {
        assert_eq!(
            file.set(TABLE, props).unwrap_err().code(),
            Code::InvalidArgument
        );
    }
    let err = file
        .set(TABLE, props! {Key::wire("columns")=>"Name,name"})
        .unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    let err = file
        .add(
            "/Sheet1",
            NewNode::wire("table").prop(Key::wire("Range"), "A1:B3"),
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("Range"));
}

#[test]
fn column_totals_keep_their_positions_after_rename() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    use litchi_xlsb::package::table::{Column, Range, Table, TotalsRowFunction};
    let mut ws = Worksheet::new("Sheet1");
    ws.add_table(Table {
        id: 1,
        display_name: Some("Invoice".into()),
        range: Range {
            last_row: 2,
            last_column: 1,
            ..Range::default()
        },
        columns: vec![
            Column {
                id: 1,
                caption: Some("Item".into()),
                totals_row_label: Some("Total".into()),
                ..Column::default()
            },
            Column {
                id: 2,
                caption: Some("Cost".into()),
                totals_row_function: TotalsRowFunction::Sum,
                ..Column::default()
            },
        ],
        ..Table::default()
    })
    .unwrap();
    let mut builder = Builder::new();
    builder.add_worksheet(ws);
    let file = litchi_ops::open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let edited = file
        .set(TABLE, props! {Key::wire("columns") => "Product,Price"})
        .unwrap();
    assert_eq!(prop(&edited, TABLE, "totalFunction").unwrap(), "none,sum");
    assert_eq!(prop(&edited, TABLE, "totalLabel").unwrap(), "Total,");
}

#[test]
fn query_table_columns_use_captions_and_preserve_external_field_ids() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-connections.xlsb")
            .to_vec(),
    )
    .unwrap();
    let path = file
        .query("listobject")
        .unwrap()
        .next()
        .unwrap()
        .unwrap()
        .positional_path()
        .to_string();
    assert_eq!(prop(&file, &path, "columns").unwrap(), "ID,Category,Amount");
    let same = file
        .set(
            path.as_str(),
            props! {Key::wire("columns") => "ID,Category,Amount"},
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    let err = file
        .set(path.as_str(), props! {Key::wire("CoLumns") => "A,B,C"})
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("CoLumns"));
}

#[test]
fn totals_need_a_free_row_and_hidden_headers_have_no_filter() {
    let path = "/sheet[2]/table[1]";
    let before = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-visual-analytics.xlsb")
            .to_vec(),
    )
    .unwrap();
    let totals = before
        .set(
            path,
            props! {Key::wire("totalRow") => true, Key::wire("headerRow") => false},
        )
        .unwrap();
    assert_eq!(prop(&totals, path, "ref").unwrap(), "A1:F10");
    let native = litchi_xlsb::Package::from_bytes(&totals.to_bytes().unwrap()).unwrap();
    assert!(
        native.workbook().unwrap().structured_tables()[0]
            .1
            .auto_filter
            .is_none()
    );
    let hidden = totals
        .set(path, props! {Key::wire("totalRow")=>false})
        .unwrap();
    assert_eq!(prop(&hidden, path, "ref").unwrap(), "A1:F9");
    let occupied = before
        .set("/sheet[2]/A10", props! {Key::wire("value")=>"Keep"})
        .unwrap();
    let err = occupied
        .set(path, props! {Key::wire("showTotals")=>true})
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("showTotals"));
}

#[test]
fn table_names_agree_in_both_orders() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("table").prop(Key::wire("ref"), "A1:C4"),
        )
        .unwrap()
        .file;
    for keys in [
        props! {Key::wire("name")=>"Sales",Key::wire("DisplayNAME")=>"Table1"},
        props! {Key::wire("DisplayNAME")=>"Table1",Key::wire("name")=>"Sales"},
    ] {
        let err = file.set(TABLE, keys).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("DisplayNAME"));
    }
    for name in ["R", "C", "RC1", "A1", "R23C", "not valid"] {
        assert_eq!(
            file.set(TABLE, props! {Key::wire("name")=>name})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
    let edited = file
        .set(TABLE, props! {Key::wire("name")=>"Sales"})
        .unwrap();
    assert_eq!(prop(&edited, TABLE, "displayName").unwrap(), "Sales");
}

#[test]
fn cell_edits_replace_the_binary_total_and_preserve_the_other_columns() {
    use litchi_ops::{BatchItem, BatchMode};
    use litchi_xlsb::package::table::TotalsRowFunction;
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("ref"), "A1:B4")
                .prop(Key::wire("columns"), "Name,Price")
                .prop(Key::wire("totalRow"), true),
        )
        .unwrap()
        .file;
    let item = |path: &'static str, key: &'static str, value: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::new().with(Key::wire(key), value));
        item
    };
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let formula = item("/Sheet1/B4", "formula", "SUM(B2:B3)");
        let edit = file
            .batch(
                [
                    item("/Sheet1/A1", "value", "Product"),
                    formula.clone(),
                    item("/Sheet1/A4", "value", "Total"),
                ],
                mode,
            )
            .unwrap();
        let bytes = edit.file().to_bytes().unwrap();
        assert_eq!(
            edit.file()
                .apply(&formula)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let native = litchi_xlsb::Package::from_bytes(&bytes).unwrap();
        let list = &native.workbook().unwrap().structured_tables()[0].1;
        assert_eq!(list.columns[0].totals_row_label.as_deref(), Some("Total"));
        let col = &list.columns[1];
        assert_eq!(col.totals_row_function, TotalsRowFunction::Custom);
        let total = col.totals_row_formula.as_ref().unwrap();
        assert!(!total.tokens.is_empty());
        let mut number = BatchItem::new("set");
        number.path = Some("/Sheet1/B4".into());
        number.props = Some(Props::new().with(Key::wire("value"), 42));
        let cleared = edit
            .file()
            .batch([item("/Sheet1/A4", "clear", "true"), number], mode)
            .unwrap();
        assert_eq!(prop(cleared.file(), TABLE, "totalLabel"), None);
        assert_eq!(
            prop(cleared.file(), TABLE, "totalFunction").as_deref(),
            Some("none,custom")
        );
        let saved = litchi_xlsb::Package::from_bytes(&cleared.file().to_bytes().unwrap()).unwrap();
        let list = &saved.workbook().unwrap().structured_tables()[0].1;
        assert!(list.columns[1].totals_row_formula.is_none());
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn shifting_a_table_moves_both_copies_of_the_total_formula() {
    use litchi_xlsb::package::formula::text::Compiler;
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("ref"), "A3:B6")
                .prop(Key::wire("columns"), "Name,Amount")
                .prop(Key::wire("totalRow"), true),
        )
        .unwrap()
        .file
        .set(
            "/Sheet1/B6",
            props! { Key::wire("formula") => "SUM(B4:B5)" },
        )
        .unwrap();
    let mut remove = litchi_ops::BatchItem::new("remove");
    remove.path = Some("/Sheet1/row[2]".into());
    let moved = file.apply(remove).unwrap().into_file();
    let expected = "SUM(B3:B4)";
    assert_eq!(
        prop(&moved, "/Sheet1/B5", "formula").as_deref(),
        Some(expected)
    );
    let native = litchi_xlsb::Package::from_bytes(&moved.to_bytes().unwrap()).unwrap();
    let columns = &native.workbook().unwrap().structured_tables()[0].1.columns;
    assert_eq!(
        columns[1].totals_row_formula.as_ref().unwrap().tokens,
        Compiler::compile(expected).unwrap().rgce
    );
}
