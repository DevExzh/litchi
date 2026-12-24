//! Table headings: completed at creation, renamed with their cells, and the
//! ranges and names a table cannot take. Also the removal of a table.
use super::{STRINGS, both, kitchen, small_sheet, styles, workbook};
use crate::batch::{Options, Unsupported};
use crate::{BatchItem, BatchMode, Code, File, ItemResult, Key, Props, props};
use litchi_xlsx::{Cell, Package, Value};

fn add(props: impl crate::IntoProps<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/Data".into());
    item.kind = Some("table".into());
    item.props = Some(Props::from_props(props).unwrap());
    item
}

fn set(path: &'static str, props: impl crate::IntoProps<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_props(props).unwrap());
    item
}

fn value(path: &'static str, text: &'static str) -> BatchItem<'static> {
    set(path, props! {Key::wire("value")=>text})
}

fn grid(rows: &str) -> Vec<u8> {
    workbook(&[small_sheet("Data", rows)], "", STRINGS, &styles())
}

/// The column names of a table; each must equal the text of its heading cell.
fn headings(file: &File, table: &str) -> Vec<String> {
    let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let (sheet, part) = package.workbook_ref().table(table).unwrap().unwrap();
    let area = part.table().header_range().unwrap().unwrap();
    let names: Vec<_> = part.table().columns.iter().map(|c| c.heading()).collect();
    for (i, name) in names.iter().enumerate() {
        let at = litchi_sheet::Cell::at(
            area.start().row().get(),
            area.start().column().get() + i as u32,
        )
        .unwrap();
        assert_eq!(
            sheet.cell(at).unwrap().stored(),
            Some(&Cell::Value(Value::text(name.as_str()))),
            "{at}"
        );
    }
    names
}

fn opc(file: &File) -> litchi_opc::OpcPackage {
    let bytes = file.to_bytes().unwrap();
    litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap()
}

fn undone(file: &File, commit: &crate::transaction::Commit<crate::batch::Applied>) {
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
}

const TYPED: &str = r#"<row r="1"><c r="A1"><v>2020</v></c><c r="B1" t="b"><v>1</v></c><c r="C1" s="3"><v>45000</v></c><c r="D1"><f>1+1</f><v>2</v></c><c r="E1" t="inlineStr"><is><t xml:space="preserve">Two
lines</t></is></c></row><row r="2"><c r="A2"><v>1</v></c></row>"#;

#[test]
fn typed_headings_become_the_text_that_the_cell_shows() {
    for file in both(&grid(TYPED)).map(File::Xlsx) {
        let commit = file
            .apply(&add(props! {Key::wire("ref")=>"A1:E2"}))
            .unwrap();
        let names = headings(commit.file(), "Table1");
        assert_eq!(names[..2], ["2020", "TRUE"]);
        assert!(
            names[2].contains('-') || names[2].contains('/'),
            "{names:?}"
        );
        assert_eq!(names[3..], ["2", "Two\nlines"]);
        undone(&file, &commit);
        let explicit = file
            .apply(&add(
                props! {Key::wire("ref")=>"A1:E2",Key::wire("columns")=>"2020,TRUE,45000,2,x"},
            ))
            .unwrap();
        assert_eq!(
            headings(explicit.file(), "Table1"),
            ["2020", "TRUE", "45000", "2", "x"]
        );
        let dump = commit.file().dump().unwrap();
        assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
        let replay = crate::create(litchi_core::FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(headings(replay.file(), "Table1"), names);
    }
}

#[test]
fn a_formula_without_a_result_is_not_replaced_by_a_heading() {
    let file = crate::open_bytes(grid(
        r#"<row r="1"><c r="A1"><f>1+1</f></c></row><row r="3"><c r="B3"><f>1+1</f></c></row>"#,
    ))
    .unwrap();
    for item in [
        add(props! {Key::wire("rAnge")=>"A1:B2"}),
        add(props! {Key::wire("rAnge")=>"A1:B2",Key::wire("columns")=>"a,b"}),
    ] {
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("rAnge"));
    }
    // Showing the totals row must not take over a formula below the table.
    let table = file
        .apply(&add(props! {Key::wire("ref")=>"B1:C2"}))
        .unwrap()
        .into_file();
    assert!(
        table
            .apply(&set("/Data/table[1]", props! {Key::wire("totalRow")=>true}))
            .is_err()
    );
}

#[test]
fn completed_headings_leave_later_names_alone() {
    let file = crate::open_bytes(grid("")).unwrap();
    for (columns, expected) in [
        ("Item,item,Column2", ["Item", "item2", "Column2"]),
        ("Item,Item,Item2", ["Item", "Item3", "Item2"]),
        ("Item,,Column2", ["Item", "Column3", "Column2"]),
        ("Column1,,", ["Column1", "Column2", "Column3"]),
    ] {
        let commit = file
            .apply(&add(
                props! {Key::wire("ref")=>"A1:C3",Key::wire("columns")=>columns},
            ))
            .unwrap();
        assert_eq!(headings(commit.file(), "Table1"), expected);
    }
}

#[test]
fn a_heading_cell_renames_its_column() {
    let items = [
        add(props! {Key::wire("ref")=>"A1:B3",Key::wire("name")=>"New"}),
        value("/Data/A1", "Name"),
        value("/Data/B1", "2021"),
        set("/Data/B1", props! {Key::wire("bold")=>true}),
        value("/Data/A2", "Item"),
    ];
    for file in both(&grid(TYPED)).map(File::Xlsx) {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch(&items, mode).unwrap();
            assert_eq!(headings(batch.file(), "New"), ["Name", "2021"]);
        }
    }
    // A table that was already in the file.
    for file in both(&kitchen()).map(File::Xlsx) {
        let changed = file
            .apply(&value("/Data/A1", "Area & \"zone\""))
            .unwrap()
            .into_file();
        assert_eq!(
            headings(&changed, "Sales"),
            ["Area & \"zone\"", "Sales", "Status"]
        );
        let back = changed
            .apply(&value("/Data/A1", "Region"))
            .unwrap()
            .into_file();
        let table = |file: &File| {
            let uri = litchi_opc::PackURI::new("/xl/tables/table1.xml").unwrap();
            opc(file).get_part(&uri).unwrap().blob().to_vec()
        };
        assert_eq!(table(&back), table(&file));
        let round = file
            .batch(
                &[value("/Data/A1", "Area"), value("/Data/A1", "Region")],
                BatchMode::Atomic,
            )
            .unwrap();
        assert_eq!(table(round.file()), table(&file));
    }
}

#[test]
fn a_refused_heading_names_its_key_and_applies_the_rest() {
    let long: &'static str = Box::leak("x".repeat(256).into_boxed_str());
    let mut book = data_with_reference();
    for (path, key, text) in [
        ("/Data/A1", "vAlue", "sTatus"),
        ("/Data/A1", "vAlue", long),
        ("/Data/A1", "Formula", "1+1"),
        ("/Data/A1", "Clear", "true"),
        ("/Data/B1", "vAlue", "Turnover"),
    ] {
        let item = set(
            path,
            Props::new()
                .with(Key::wire(key), text)
                .with(Key::wire("italic"), true),
        );
        let plain = set(path, Props::new().with(Key::wire(key), text));
        for item in [&item, &plain] {
            let error = book.apply(item).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{key} {text}");
            assert_eq!(error.property_wire(), Some(key));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().unsupported(Unsupported::Warn).mode(mode);
                let items = [value("/Data/A3", "x"), item.clone(), value("/Data/C3", "y")];
                let batch = book.batch_with(&items, &options).unwrap();
                let ItemResult::Applied(result) = &batch.value()[1] else {
                    panic!("the heading command failed")
                };
                assert_eq!(result.warnings[0].property_wire(), Some(key));
                assert_eq!(result.warnings[0].item(), Some(1));
                let italic = std::ptr::eq(item, &plain)
                    || batch
                        .file()
                        .get(path)
                        .unwrap()
                        .view()
                        .format()
                        .unwrap()
                        .any(|p| p.key() == "font.italic" && p.to_string() == "true");
                assert!(italic);
                assert_eq!(
                    headings(batch.file(), "Sales"),
                    ["Region", "Sales", "Status"]
                );
            }
            let error = book
                .batch(&[value("/Data/A3", "x"), item.clone()], BatchMode::Atomic)
                .unwrap_err();
            assert_eq!(error.item(), Some(1));
        }
    }
    // Only the case differs, so the formula still names the column.
    book = book.apply(&value("/Data/B1", "SALES")).unwrap().into_file();
    assert_eq!(headings(&book, "Sales"), ["Region", "SALES", "Status"]);
}

#[test]
fn a_batch_counts_the_formulas_that_it_has_already_changed() {
    let formula = |text| set("/Notes/H1", props! {Key::wire("formula")=>text});
    let file = data_with_reference();
    let items = [
        formula("SUM(Sales[Region])"),
        value("/Data/B1", "Turnover"),
        formula("SUM(Sales[Turnover])"),
        value("/Data/A1", "Area"),
    ];
    let commit = file.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(
        headings(commit.file(), "Sales"),
        ["Area", "Turnover", "Status"]
    );
    let error = file
        .batch(
            &[
                formula("SUM(Sales[[#Data],[Status]])"),
                value("/Data/C1", "x"),
            ],
            BatchMode::Atomic,
        )
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.property_wire(), Some("value"));
}

/// The kitchen workbook with a formula that uses `Sales[Sales]`.
fn data_with_reference() -> File {
    crate::open_bytes(kitchen())
        .unwrap()
        .apply(&set(
            "/Notes/H1",
            props! {Key::wire("formula")=>"SUM(Sales[Sales])"},
        ))
        .unwrap()
        .into_file()
}

#[test]
fn a_table_cannot_cover_arrays_data_tables_or_pivots() {
    let rows = r#"<row r="1"><c r="A1"><f t="array" ref="A1:B3">ROW(A1:B3)</f><v>1</v></c><c r="D1"><f t="array" ref="D1">1</f><v>1</v></c></row><row r="2"><c r="F2"><f t="dataTable" ref="F2:F4" r1="A9"/><v>1</v></c></row>"#;
    let file = crate::open_bytes(grid(rows)).unwrap();
    for area in ["A1:B3", "B2:C3", "A3:A6", "E3:F9", "F1:F2"] {
        let error = file
            .apply(&add(props! {Key::wire("Ref")=>area}))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{area}");
        assert_eq!(error.property_wire(), Some("Ref"));
    }
    let table = file
        .apply(&add(props! {Key::wire("ref")=>"A4:A6"}))
        .unwrap()
        .into_file();
    let error = table
        .apply(&set("/Data/table[1]", props! {Key::wire("raNge")=>"A3:A6"}))
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("raNge"));
    // One cell with an array formula is allowed below the headings.
    let below = grid(r#"<row r="2"><c r="A2"><f t="array" ref="A2">1</f><v>1</v></c></row>"#);
    let below = crate::open_bytes(below).unwrap();
    below
        .apply(&add(props! {Key::wire("ref")=>"A1:A3"}))
        .unwrap();
}

#[test]
fn the_header_row_returns_with_its_filter_buttons() {
    for file in both(&kitchen()).map(File::Xlsx) {
        let row = |on: bool| set("/Data/table[1]", props! {Key::wire("headerRow")=>on});
        let batch = file
            .batch(&[row(false), row(true), row(true)], BatchMode::Atomic)
            .unwrap();
        let package = Package::from_bytes(&batch.file().to_bytes().unwrap()).unwrap();
        let (_, part) = package.workbook_ref().table("Sales").unwrap().unwrap();
        assert_eq!(part.table().auto_filter_range.as_deref(), Some("A1:C5"));
    }
}

#[test]
fn both_stored_names_can_be_set_again_when_they_differ() {
    let mut data = super::data_sheet();
    data.table = data
        .table
        .map(|t| t.replace(r#"displayName="Sales""#, r#"displayName="Shown""#));
    let file = crate::open_bytes(workbook(&[data], "", STRINGS, &styles())).unwrap();
    for reverse in [false, true] {
        let mut pairs = [("name", "Sales"), ("displayName", "Shown")];
        if reverse {
            pairs.reverse();
        }
        let same = pairs
            .into_iter()
            .fold(Props::new(), |p, (k, v)| p.with(Key::wire(k), v));
        let commit = file.apply(&set("/Data/table[1]", same)).unwrap();
        assert!(!commit.value().changed);
        assert_eq!(commit.file().to_bytes().unwrap(), file.to_bytes().unwrap());
    }
    let mixed = props! {Key::wire("name")=>"Sales",Key::wire("displayName")=>"Third"};
    let error = file.apply(&set("/Data/table[1]", mixed)).unwrap_err();
    assert_eq!(error.property_wire(), Some("displayName"));
}

#[test]
fn removal_keeps_the_cells_and_other_tables() {
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/Data/table[1]".into());
    for file in both(&kitchen()).map(File::Xlsx) {
        let two = file
            .apply(&add(
                props! {Key::wire("ref")=>"H1:I3",Key::wire("name")=>"Other"},
            ))
            .unwrap()
            .into_file();
        let commit = two.apply(&remove).unwrap();
        undone(&two, &commit);
        assert_eq!(headings(commit.file(), "Other"), ["Column1", "Column2"]);
        assert!(commit.file().get("/Data/table[@name=Sales]").is_err());
        let last = commit.file().apply(&remove).unwrap().into_file();
        let package = opc(&last);
        let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
        let sheet = package.get_part(&uri).unwrap();
        assert!(!String::from_utf8_lossy(sheet.blob()).contains("tableParts"));
        assert!(sheet.rels().iter().next().is_none());
        let text = |file: &File| {
            let node = file.get("/Data/C1").unwrap();
            node.view().text().unwrap().unwrap().into_owned()
        };
        assert_eq!(text(&last), text(&file));
        // Without its table, the former heading is an ordinary cell.
        last.apply(&value("/Data/B1", "Region")).unwrap();
    }
    let error = data_with_reference().apply(&remove).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
}
