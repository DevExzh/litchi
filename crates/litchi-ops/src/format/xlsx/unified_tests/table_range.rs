//! The rows of a table: the totals row below the given range, the data row
//! that every table needs, and the headings that formulas in a workbook use.
use super::{STRINGS, both, small_sheet, styles, workbook};
use crate::batch::{Options, Unsupported};
use crate::{BatchItem, BatchMode, Code, File, Key, Props, create, props};
use litchi_core::FileFormat;
use litchi_xlsx::{Cell, Package};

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

fn total(range: &'static str, functions: &'static str) -> BatchItem<'static> {
    add(
        props! {Key::wire("ref")=>range,Key::wire("showTotals")=>true,Key::wire("totalsRowFunction")=>functions},
    )
}

/// `Region`, `Sales` and `Q` over three records in A1:C4, then more rows.
fn records(below: &str) -> Vec<u8> {
    let text =
        |at: &str, text: &str| format!(r#"<c r="{at}" t="inlineStr"><is><t>{text}</t></is></c>"#);
    let mut rows = format!(
        r#"<row r="1">{}{}{}</row>"#,
        text("A1", "Region"),
        text("B1", "Sales"),
        text("C1", "Q")
    );
    for (row, region) in [(2, "N"), (3, "S"), (4, "T")] {
        rows += &format!(
            r#"<row r="{row}">{}<c r="B{row}"><v>{row}</v></c><c r="C{row}"><v>1</v></c></row>"#,
            text(&format!("A{row}"), region)
        );
    }
    let sheet = small_sheet("Data", &(rows + below));
    workbook(&[sheet], "", STRINGS, &styles())
}

fn stored(file: &File, at: &str) -> Option<String> {
    let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let sheet = package.workbook_ref().sheet(0).unwrap().unwrap();
    let at = litchi_sheet::Cell::from_a1(at).unwrap();
    match sheet.cell(at).unwrap().stored()? {
        Cell::Formula(formula) => Some(format!("={}", formula.text())),
        Cell::Value(value) => Some(format!("{value:?}")),
        _ => None,
    }
}

/// The range, the filter range and the totals functions of `Table1`.
fn table(file: &File) -> (String, Option<String>, Vec<String>) {
    let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let (_, part) = package.workbook_ref().table("Table1").unwrap().unwrap();
    let table = part.table();
    (
        table.ref_range.clone(),
        table.auto_filter_range.clone(),
        table
            .columns
            .iter()
            .map(|c| c.totals_row_function.map_or("none", |f| f.as_str()).into())
            .collect(),
    )
}

fn replayed(file: &File) -> File {
    let dump = file.dump().unwrap();
    let copy = create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    assert_eq!(copy.dump().unwrap().items(), dump.items());
    copy
}

#[test]
fn a_totals_row_goes_below_the_last_record() {
    for file in both(&records("")).map(File::Xlsx) {
        let after = file
            .apply(total("A1:C4", "none,sum,average"))
            .unwrap()
            .into_file();
        for at in ["A4", "B4", "C4"] {
            assert_eq!(stored(&after, at), stored(&file, at), "{at}");
        }
        assert_eq!(stored(&after, "B5").unwrap(), "=SUBTOTAL(109,B2:B4)");
        assert_eq!(stored(&after, "C5").unwrap(), "=SUBTOTAL(101,C2:C4)");
        let expected = (
            "A1:C5".to_owned(),
            Some("A1:C4".to_owned()),
            ["none", "sum", "average"].map(str::to_owned).to_vec(),
        );
        assert_eq!(table(&after), expected);
        assert_eq!(table(&replayed(&after)), expected);
        // Without functions, `add` and `set` agree.
        let added = file
            .apply(add(
                props! {Key::wire("ref")=>"A1:C4",Key::wire("totalRow")=>true},
            ))
            .unwrap()
            .into_file();
        let set = file
            .apply(add(props! {Key::wire("ref")=>"A1:C4"}))
            .unwrap()
            .file()
            .apply(set("/Data/table[1]", props! {Key::wire("totalRow")=>true}))
            .unwrap()
            .into_file();
        assert_eq!(table(&added), table(&set));
    }
}

#[test]
fn a_totals_row_does_not_take_another_record() {
    let row = r#"<row r="5"><c r="B5"><v>9</v></c></row>"#;
    let formula = r#"<row r="5"><c r="B5"><f>SUM(B2:B4)</f><v>9</v></c></row>"#;
    let merged = |bytes: Vec<u8>| {
        crate::open_bytes(bytes)
            .unwrap()
            .apply(set("/Data/A5:B6", props! {Key::wire("merge")=>true}))
            .unwrap()
            .into_file()
    };
    let array = r#"<row r="5"><c r="B5"><f t="array" ref="B5:B6">ROW(B2:B3)</f><v>1</v></c></row>"#;
    let neighbour = crate::open_bytes(records(""))
        .unwrap()
        .apply(add(
            props! {Key::wire("ref")=>"C5:D7",Key::wire("headerRow")=>false,Key::wire("name")=>"Below"},
        ))
        .unwrap()
        .into_file();
    for file in [
        crate::open_bytes(records(row)).unwrap(),
        crate::open_bytes(records(formula)).unwrap(),
        crate::open_bytes(records(array)).unwrap(),
        merged(records("")),
        neighbour,
    ] {
        for item in [
            total("A1:C4", "none,sum"),
            add(props! {Key::wire("ref")=>"A1:C4",Key::wire("showTotals")=>true}),
        ] {
            let error = file.apply(&item).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some("showTotals"));
            // The rest of the request still makes a table over the records.
            let options = Options::new().unsupported(Unsupported::Warn);
            let commit = file.apply_with(&item, &options).unwrap();
            assert_eq!(
                commit.value().warnings[0].property_wire(),
                Some("showTotals")
            );
            assert_eq!(stored(commit.file(), "B5"), stored(&file, "B5"));
        }
    }
    let file = crate::open_bytes(records("")).unwrap();
    let error = file.apply(total("A1048575:C1048576", "sum")).unwrap_err();
    assert_eq!(error.property_wire(), Some("showTotals"));
}

#[test]
fn a_row_that_already_holds_the_totals_keeps_its_cells() {
    let below = r#"<row r="5"><c r="A5" t="inlineStr"><is><t>Total</t></is></c><c r="B5"><f>SUBTOTAL(109,Table1[Sales])</f><v>9</v></c><c r="C5"><f>MAX(C2:C4)*2</f><v>2</v></c></row>"#;
    for file in both(&records(below)).map(File::Xlsx) {
        let after = file
            .apply(total("A1:C4", "none,sum,custom"))
            .unwrap()
            .into_file();
        for file in [&after, &replayed(&after)] {
            assert_eq!(stored(file, "B5").unwrap(), "=SUBTOTAL(109,Table1[Sales])");
            assert_eq!(table(file).0, "A1:C5");
            assert_eq!(table(file).2, ["none", "sum", "custom"]);
        }
        assert!(file.apply(total("A1:C4", "none,average")).is_err());
        // Excel needs a custom total without a formula for a literal number.
        let changed = after
            .apply(set("/Data/B5", props! {Key::wire("value")=>9}))
            .unwrap()
            .into_file();
        assert!(changed.dump().unwrap().warnings().is_empty());
        let copy = replayed(&changed);
        assert_eq!(stored(&copy, "B5"), stored(&changed, "B5"));
        for file in [&changed, &copy] {
            assert_eq!(table(file).2, ["none", "custom", "custom"]);
            let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
            let (_, part) = package.workbook_ref().table("Table1").unwrap().unwrap();
            let columns = &part.table().columns;
            assert!(columns[1].totals_row_formula.is_none());
            assert_eq!(
                columns[2].totals_row_formula.as_ref().unwrap().text,
                "MAX(C2:C4)*2"
            );
        }
    }
}

#[test]
fn a_table_needs_a_data_row() {
    for file in both(&records("")).map(File::Xlsx) {
        for total in [false, true] {
            let error = file
                .apply(add(
                    props! {Key::wire("raNge")=>"A1:C1",Key::wire("totalRow")=>total},
                ))
                .unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some("raNge"));
        }
        file.apply(add(
            props! {Key::wire("ref")=>"A1:C1",Key::wire("autoExpand")=>true},
        ))
        .unwrap();
        // Without headings the one row is a data row, until it becomes the heading.
        let single = file
            .apply(add(
                props! {Key::wire("ref")=>"A2:C2",Key::wire("headerRow")=>false},
            ))
            .unwrap()
            .into_file();
        let error = single
            .apply(set(
                "/Data/table[1]",
                props! {Key::wire("showHeader")=>true},
            ))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("showHeader"));
        let table = file
            .apply(add(props! {Key::wire("ref")=>"A1:C4"}))
            .unwrap()
            .into_file();
        let error = table
            .apply(set("/Data/table[1]", props! {Key::wire("Range")=>"A1:C1"}))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("Range"));
    }
}

/// A state that a table cannot have skips its key; the other keys apply.
#[test]
fn a_refused_layout_applies_the_other_keys() {
    let base = |below, range: &'static str, header: bool| {
        crate::open_bytes(records(below))
            .unwrap()
            .apply(add(
                props! {Key::wire("ref")=>range,Key::wire("headerRow")=>header},
            ))
            .unwrap()
            .into_file()
    };
    let row = r#"<row r="5"><c r="B5"><v>9</v></c></row>"#;
    let array = r#"<row r="5"><c r="B5"><f t="array" ref="B5:B6">ROW(B2:B3)</f><v>1</v></c></row>"#;
    for (file, key, value) in [
        (base("", "A1:C4", true), "raNge", "A1:C1"),
        (base(array, "A1:C4", true), "raNge", "A1:C5"),
        (base("", "A2:C2", false), "shOwHeader", "true"),
        (base(row, "A1:C4", true), "shOwTotals", "true"),
        (base(array, "A1:C4", true), "shOwTotals", "true"),
        (base("", "A1048575:C1048576", true), "shOwTotals", "true"),
    ] {
        let item = set(
            "/Data/table[1]",
            Props::new()
                .with(Key::wire(key), value)
                .with(Key::wire("firstCol"), true),
        );
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key} {value}");
        assert_eq!(error.property_wire(), Some(key));
        let options = Options::new().unsupported(Unsupported::Warn);
        let single = file.apply_with(&item, &options).unwrap();
        assert_eq!(single.value().warnings.len(), 1);
        assert_eq!(single.value().warnings[0].property_wire(), Some(key));
        let mut files = vec![single.into_file()];
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let other = set("/Data/J1", props! {Key::wire("value")=>"x"});
            let options = Options::new().unsupported(Unsupported::Warn).mode(mode);
            let batch = file.batch_with(&[other, item.clone()], &options).unwrap();
            let crate::ItemResult::Applied(result) = &batch.value()[1] else {
                panic!("the table command failed")
            };
            assert_eq!(result.warnings.len(), 1);
            assert_eq!(result.warnings[0].property_wire(), Some(key));
            files.push(batch.into_file());
        }
        for changed in files {
            assert_eq!(table(&changed), table(&file));
            let node = changed.get("/Data/table[1]").unwrap();
            let first = node
                .view()
                .format()
                .unwrap()
                .any(|p| p.key().eq_ignore_ascii_case("firstCol") && p.to_string() == "true");
            assert!(first, "{key} {value}");
        }
    }
}

#[test]
fn a_refused_range_does_not_cost_the_totals_row() {
    let file = crate::open_bytes(records(""))
        .unwrap()
        .apply(add(props! {Key::wire("ref")=>"A1:C4"}))
        .unwrap()
        .into_file();
    let item = set(
        "/Data/table[1]",
        props! {Key::wire("ref")=>"A1:C1",Key::wire("totalRow")=>true},
    );
    let options = Options::new().unsupported(Unsupported::Warn);
    let commit = file.apply_with(&item, &options).unwrap();
    assert_eq!(commit.value().warnings.len(), 1);
    assert_eq!(commit.value().warnings[0].property_wire(), Some("ref"));
    assert_eq!(table(commit.file()).0, "A1:C5");
    // A range of another width and a long heading are wrong values.
    let error = file
        .apply(set("/Data/table[1]", props! {Key::wire("ref")=>"A1:B4"}))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("ref"));
    let long: &'static str = Box::leak("x".repeat(256).into_boxed_str());
    let error = file
        .apply(add(
            props! {Key::wire("ref")=>"E1:F3",Key::wire("columns")=>long},
        ))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("columns"));
}

#[test]
fn one_scan_tells_the_tables_apart() {
    let file = crate::open_bytes(records("")).unwrap();
    let formula = |path, text| set(path, props! {Key::wire("formula")=>text});
    let tables = [
        add(props! {Key::wire("ref")=>"A1:C4"}),
        add(
            props! {Key::wire("ref")=>"F1:G4",Key::wire("columns")=>"Sales,Q",Key::wire("name")=>"Table10"},
        ),
        formula("/Data/J1", "SUM(Table10[Sales])+SUM(Table1[Q])"),
        formula("/Data/C3", "[@Region]"),
    ];
    let file = file.batch(&tables, BatchMode::Atomic).unwrap().into_file();
    let rename = |path| set(path, props! {Key::wire("value")=>"Net"});
    for (path, free) in [
        ("/Data/A1", false),
        ("/Data/B1", true),
        ("/Data/C1", false),
        ("/Data/F1", false),
        ("/Data/G1", true),
    ] {
        assert_eq!(file.apply(rename(path)).is_ok(), free, "{path}");
    }
    let both = file
        .batch(&[rename("/Data/B1"), rename("/Data/G1")], BatchMode::Atomic)
        .unwrap();
    let names = |table| {
        let package = Package::from_bytes(&both.file().to_bytes().unwrap()).unwrap();
        let (_, part) = package.workbook_ref().table(table).unwrap().unwrap();
        part.table()
            .column_names()
            .into_iter()
            .map(str::to_owned)
            .collect::<Vec<_>>()
    };
    assert_eq!(names("Table1"), ["Region", "Net", "Q"]);
    assert_eq!(names("Table10"), ["Sales", "Net"]);
}

#[test]
fn unreadable_formulas_are_named() {
    let bytes = include_bytes!(
        "../../../../../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/tdf66377.xlsx"
    );
    let file = crate::open_bytes(bytes.to_vec()).unwrap();
    let error = file
        .apply(set("/sheet[1]/B2", props! {Key::wire("value")=>"Country"}))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("value"));
    let text = std::error::Error::source(&error).unwrap().to_string();
    assert!(
        text.contains("the conditional formatting of /sheet[1]"),
        "{text}"
    );
}
