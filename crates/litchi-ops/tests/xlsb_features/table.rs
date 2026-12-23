//! XLSB table parts, column captions and physical header cells.

use super::*;
use litchi_ops::{Key, Props};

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
                    .prop(Key::wire("name"), "Data")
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
            ("name", "Data"),
            ("displayName", "Sales"),
            ("ref", "A1:C6"),
            ("columns", "Item,Qty,Cost"),
            ("style", "TableStyleDark3"),
            ("firstCol", "true"),
            ("lastCol", "true"),
            ("bandedCols", "true"),
            ("totalRow", "true"),
        ] {
            assert_eq!(prop(&file, TABLE, key).as_deref(), Some(value), "{key}");
        }
        assert_eq!(prop(&file, "/Sheet1/B1", "value").unwrap(), "Qty");
        assert_eq!(prop(&file, "/Sheet1/D1", "value").unwrap(), "untouched");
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
        let first=second.file.set(TABLE,props!{Key::wire("name")=>"SalesData",Key::wire("displayName")=>"NewSales",Key::wire("columns")=>"Product,Count,Price"}).unwrap();
        assert_eq!(
            prop(&first, "/table[@name=NewSales]", "name").unwrap(),
            "SalesData"
        );
        assert_eq!(prop(&first, "/Sheet1/B1", "value").unwrap(), "Count");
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
        assert_eq!(prop(&edited, "/Sheet1/B2", "value").unwrap(), "One");
        assert_eq!(prop(&edited, "/Sheet1/C2", "value").unwrap(), "Two");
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
