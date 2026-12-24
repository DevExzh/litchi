//! A table and the worksheet cells below it: header cells hold the captions
//! as text in both directions, and a range keeps clear of other owners.

use super::*;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Key, PropValue, Props};

pub(super) const TABLE: &str = "/Sheet1/table[1]";

pub(super) fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    node.view()
        .text()
        .unwrap()
        .map(|text| text.into_owned())
        .unwrap_or_default()
}

fn kind(file: &File, path: &str) -> String {
    prop(file, path, "type").unwrap()
}

fn value(path: &str, value: impl Into<PropValue<'static>>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(Props::new().with(Key::wire("value"), value));
    item
}

pub(super) fn filled(cells: &[(&str, &'static str)]) -> File {
    let items: Vec<_> = cells
        .iter()
        .map(|(cell, text)| value(&format!("/Sheet1/{cell}"), *text))
        .collect();
    workbook()
        .batch(items, BatchMode::Atomic)
        .unwrap()
        .into_file()
}

pub(super) fn table(file: &File, range: &'static str) -> litchi_ops::Result<File> {
    file.add(
        "/Sheet1",
        NewNode::wire("table").prop(Key::wire("ref"), range),
    )
    .map(|added| added.file)
}

pub(super) fn sales() -> File {
    table(
        &filled(&[("A1", "Item"), ("B1", "Qty"), ("C1", "Cost")]),
        "A1:C4",
    )
    .unwrap()
}

pub(super) fn office(name: &str) -> File {
    let root = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/"
    );
    litchi_ops::open_bytes(std::fs::read(format!("{root}{name}.xlsb")).unwrap()).unwrap()
}

#[test]
fn header_cells_of_every_type_become_the_shown_text() {
    let mut file = workbook();
    for (cell, props) in [
        (
            "A1",
            props! {Key::wire("value") => 2020, Key::wire("numberformat") => "0"},
        ),
        (
            "B1",
            props! {Key::wire("value") => true, Key::wire("numberformat") => "General"},
        ),
        (
            "C1",
            props! {Key::wire("value") => 45000, Key::wire("numberformat") => "yyyy-mm-dd"},
        ),
    ] {
        file = file.set(&format!("/Sheet1/{cell}"), props).unwrap();
    }
    for columns in [None, Some("2020,TRUE,2023-03-15")] {
        let mut node = NewNode::wire("table").prop(Key::wire("ref"), "A1:C3");
        if let Some(columns) = columns {
            node = node.prop(Key::wire("columns"), columns);
        }
        let added = file.add("/Sheet1", node).unwrap().file;
        assert_eq!(
            prop(&added, TABLE, "columns").unwrap(),
            "2020,TRUE,2023-03-15"
        );
        for (cell, shown) in [("A1", "2020"), ("B1", "TRUE"), ("C1", "2023-03-15")] {
            let path = format!("/Sheet1/{cell}");
            assert_eq!(text(&added, &path), shown);
            assert_eq!(kind(&added, &path), "SharedString");
        }
    }
}

#[test]
fn a_header_formula_needs_a_result() {
    let file = filled(&[("A1", "Item")])
        .set("/Sheet1/B1", props! {Key::wire("formula") => "1+1"})
        .unwrap();
    for columns in [None, Some("One,Two")] {
        let mut node = NewNode::wire("table").prop(Key::wire("Range"), "A1:B3");
        if let Some(columns) = columns {
            node = node.prop(Key::wire("columns"), columns);
        }
        let error = file.add("/Sheet1", node).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("Range"));
    }

    // Excel stored a result and a calculation order for this formula.
    let file = office("excel-conditional-drawings");
    let shown = text(&file, "/sheet[1]/B9");
    let commit = file
        .edit(|tx| {
            tx.add(
                "/sheet[1]",
                NewNode::wire("table").prop(Key::wire("ref"), "B9:B12"),
            )
        })
        .unwrap();
    let added = commit.file();
    assert_eq!(prop(added, "/sheet[1]/B9", "formula"), None);
    assert_eq!(text(added, "/sheet[1]/B9"), shown);
    let undone = commit.patch().inverse().apply(added).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn a_header_cell_renames_its_column() {
    let file = sales();
    let commit = file
        .batch(
            vec![
                value("/Sheet1/A1", "Name"),
                value("/Sheet1/B1", 2021),
                value("/Sheet1/B2", 7),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    for eager in [true, false] {
        let edited = reopen(commit.file(), eager);
        assert_eq!(prop(&edited, TABLE, "columns").unwrap(), "Name,2021,Cost");
        assert_eq!(kind(&edited, "/Sheet1/B1"), "SharedString");
        assert_eq!(kind(&edited, "/Sheet1/B2"), "Number");
    }
    let undone = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());

    let same = file
        .set("/Sheet1/B1", props! {Key::wire("value") => "Qty"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    let back = file
        .batch(
            vec![value("/Sheet1/B1", "Count"), value("/Sheet1/B1", "Qty")],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(
        prop(back.file(), TABLE, "columns").unwrap(),
        "Item,Qty,Cost"
    );

    let office = office("excel-values-formulas-chart")
        .set("/sheet[2]/B1", props! {Key::wire("value") => "Amount"})
        .unwrap();
    assert_eq!(
        prop(&office, "/sheet[2]/table[1]", "columns").unwrap(),
        "Item,Amount,Unit price,Total,Category"
    );
}

#[test]
fn a_header_cell_refuses_what_no_column_can_be_called() {
    let file = sales();
    let long = "x".repeat(256);
    for (key, value) in [
        ("Value", PropValue::from("ITEM")),
        ("text", PropValue::from("Cost")),
        ("value", PropValue::from("")),
        ("value", PropValue::from(long)),
        ("Clear", PropValue::from(true)),
        ("Formula", PropValue::from("1+1")),
    ] {
        let props = Props::new()
            .with(Key::wire(key), value)
            .with(Key::wire("bold"), true);
        let error = file.set("/Sheet1/B1", props.clone()).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key}");
        assert_eq!(error.property_wire(), Some(key));

        let mut item = BatchItem::new("set");
        item.path = Some("/Sheet1/B1".into());
        item.props = Some(props.clone());
        let warned = file
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(warned.value().warnings[0].property_wire(), Some(key));
        assert_eq!(
            prop(warned.file(), "/Sheet1/B1", "font.bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            prop(warned.file(), TABLE, "columns").unwrap(),
            "Item,Qty,Cost"
        );

        // Without the format the write joins a run of values.
        item.props = Some(
            props
                .iter()
                .take(1)
                .map(|(k, v)| (k.clone(), v.clone()))
                .collect(),
        );
        let batch = vec![value_item("/Sheet1/B2"), item, value_item("/Sheet1/B3")];
        let error = file.batch(batch, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.item(), Some(1), "{key}");
        assert_eq!(error.property_wire(), Some(key));
    }
    for path in ["/Sheet1/B1", "/Sheet1/B1:B3"] {
        assert_eq!(
            file.remove(path).unwrap_err().code(),
            Code::UnsupportedProperty
        );
    }
    assert!(file.remove("/Sheet1/B2:B3").is_ok());
}

fn value_item(path: &str) -> BatchItem<'static> {
    value(path, 5)
}

#[test]
fn import_and_replace_rename_columns() {
    let file = sales();
    // Two captions change places within one command.
    let imported = file
        .import(
            "/Sheet1",
            b"Cost,2024-01-05,Item\n1,2,3\n",
            &litchi_ops::import::Options::csv(),
        )
        .unwrap()
        .into_file();
    assert_eq!(
        prop(&imported, TABLE, "columns").unwrap(),
        "Cost,2024-01-05,Item"
    );
    assert_eq!(text(&imported, "/Sheet1/B1"), "2024-01-05");
    let error = file
        .import(
            "/Sheet1",
            b"Cost,,Item\n",
            &litchi_ops::import::Options::csv(),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);

    let mut item = BatchItem::new("set");
    item.path = Some("/".into());
    item.props = Some(
        Props::new()
            .with(Key::wire("find"), "Qty")
            .with(Key::wire("replace"), "Count"),
    );
    let replaced = file.apply_with(&item, &Options::new()).unwrap();
    assert_eq!(
        prop(replaced.file(), TABLE, "columns").unwrap(),
        "Item,Count,Cost"
    );
}

#[test]
fn a_rich_text_run_renames_its_column() {
    let file = office("excel-metadata")
        .add(
            "/sheet[1]",
            NewNode::wire("table").prop(Key::wire("ref"), "A2:A4"),
        )
        .unwrap()
        .file;
    let run = "/sheet[1]/A2/run[2]";
    let commit = file
        .edit(|tx| tx.set(run, props! {Key::wire("text") => "changed"}))
        .unwrap();
    let edited = commit.file();
    let shown = text(edited, "/sheet[1]/A2");
    assert!(shown.contains("changed"));
    assert_eq!(
        prop(edited, "/sheet[1]/table[1]", "columns").unwrap(),
        shown
    );
    let undone = commit.patch().inverse().apply(edited).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn a_range_keeps_clear_of_arrays_data_tables_and_pivot_tables() {
    for (name, sheet, range) in [
        ("excel-formula-owners", "/sheet[2]", "A3:B6"),
        ("excel-formula-owners", "/sheet[2]", "A4:B6"),
        ("excel-formula-owners", "/sheet[2]", "A2:A5"),
        ("excel-formula-owners", "/sheet[1]", "C3:C7"),
        ("excel-formula-owners", "/sheet[1]", "I3:J7"),
        ("excel-pivot-controls", "/sheet[2]", "A3:B6"),
    ] {
        let error = office(name)
            .add(
                sheet,
                NewNode::wire("table").prop(Key::wire("ref"), range.to_owned()),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{name} {range}");
        assert_eq!(error.property_wire(), Some("ref"));
    }
    // The same objects stop a table that moves.
    let file = office("excel-pivot-controls")
        .add(
            "/sheet[2]",
            NewNode::wire("table").prop(Key::wire("ref"), "H30:I33"),
        )
        .unwrap()
        .file;
    let error = file
        .set("/sheet[2]/table[1]", props! {Key::wire("Range") => "A3:B6"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("Range"));
}

#[test]
fn repeated_headings_leave_later_ones_alone() {
    let file = filled(&[
        ("A1", "Item"),
        ("B1", "item"),
        ("C1", "Column2"),
        ("E1", "item2"),
    ]);
    let file = table(&file, "A1:E3").unwrap();
    assert_eq!(
        prop(&file, TABLE, "columns").unwrap(),
        "Item,item3,Column2,Column4,item2"
    );
    let file = table(&filled(&[("A1", "Item"), ("C1", "Column2")]), "A1:C3").unwrap();
    assert_eq!(
        prop(&file, TABLE, "columns").unwrap(),
        "Item,Column3,Column2"
    );
}

#[test]
fn a_totals_row_keeps_its_texts_and_formulas() {
    let file = filled(&[("A1", "Item"), ("B1", "Qty"), ("A4", "Total")])
        .set("/Sheet1/B4", props! {Key::wire("formula") => "SUM(B2:B3)"})
        .unwrap();
    let plain = table(&file, "A1:B3").unwrap();
    let shown = plain
        .set(
            TABLE,
            props! {Key::wire("totalRow") => true, Key::wire("ref") => "A1:B4"},
        )
        .unwrap();
    assert_eq!(prop(&shown, TABLE, "totalLabel").unwrap(), "Total,");

    let formula = plain.remove("/Sheet1/A4").unwrap();
    let error = formula
        .set(TABLE, props! {Key::wire("showTotals") => true})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("showTotals"));
}

#[test]
fn filter_buttons_return_with_the_header_row() {
    let file = sales();
    let hidden = file
        .set(TABLE, props! {Key::wire("headerRow") => false})
        .unwrap();
    let shown = hidden
        .set(TABLE, props! {Key::wire("headerRow") => true})
        .unwrap();
    assert_ne!(hidden.to_bytes().unwrap(), file.to_bytes().unwrap());
    assert_eq!(shown.to_bytes().unwrap(), file.to_bytes().unwrap());
}
