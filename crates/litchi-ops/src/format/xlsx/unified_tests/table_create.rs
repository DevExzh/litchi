//! Worksheet table creation on both workbook owners.
use super::{STRINGS, both, kitchen, small_sheet, styles, workbook};
use crate::batch::{Options, Unsupported};
use crate::{BatchItem, Code, File, Key, Props, props};
use litchi_xlsx::{Cell, Package, Value};

fn add(props: impl crate::IntoProps<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/Data".into());
    item.kind = Some("listobject".into());
    item.props = Some(Props::from_props(props).unwrap());
    item
}

#[test]
fn headings_use_cached_text_and_expand_only_through_contiguous_rows() {
    let data = small_sheet(
        "Data",
        r#"<row r="1"><c r="B1" t="s"><v>0</v></c><c r="C1" t="inlineStr"><is><r><t>Re</t></r><r><t>gion</t></r></is></c><c r="D1"><v>42</v></c><c r="E1"><f>1+1</f><v>2</v></c></row><row r="2"><c r="A2"><v>1</v></c></row><row r="4"><c r="B4"><v>2</v></c></row>"#,
    );
    let bytes = workbook(&[data], "", STRINGS, &styles());
    for file in both(&bytes).map(File::Xlsx) {
        let item = add(
            props! {Key::wire("range")=>"A1:E1",Key::wire("autoExpand")=>true,Key::wire("showBandedColumns")=>true},
        );
        let commit = file.apply(&item).unwrap();
        let after = commit.file().to_bytes().unwrap();
        let package = Package::from_bytes(&after).unwrap();
        let (sheet, part) = package.workbook_ref().table("Table1").unwrap().unwrap();
        let table = part.table();
        assert_eq!(table.ref_range, "A1:E2");
        assert_eq!(
            table.column_names(),
            ["Column1", "Region", "Region2", "42", "2"]
        );
        for (col, name) in table.column_names().into_iter().enumerate() {
            let at = litchi_sheet::Cell::at(0, col as u32).unwrap();
            assert_eq!(
                sheet.cell(at).unwrap().stored(),
                Some(&Cell::Value(Value::text(name)))
            );
        }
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
        let removed = commit.file().remove("/Data/table[1]").unwrap();
        assert!(removed.get("/Data/table[1]").is_err());
        assert_eq!(
            removed
                .get("/Data/C1")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            "Region2"
        );
    }
}

#[test]
fn refuses_conflicts_by_the_requested_key_and_preserves_other_tables() {
    for file in both(&kitchen()).map(File::Xlsx) {
        for area in ["A2:D5", "D2:G3"] {
            let request = add(props! {Key::wire("raNge")=>area,Key::wire("name")=>"Extra"});
            let error = file.apply(&request).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some("raNge"));
        }
        for bad in ["sAles", "A1", "R1C1", "TOTAL"] {
            let request = add(
                props! {Key::wire("ref")=>"H1:I4",Key::wire("displayNAME")=>bad,
                Key::wire("columns")=>"Cost,Cost", Key::wire("showTotals")=>true, Key::wire("totalsRowFunction")=>"none,sum"},
            );
            let options = Options::new().unsupported(Unsupported::Warn);
            let commit = file.apply_with(&request, &options).unwrap();
            assert_eq!(
                commit.value().warnings[0].property_wire(),
                Some("displayNAME")
            );
            let package = Package::from_bytes(&commit.file().to_bytes().unwrap()).unwrap();
            let (_, part) = package.workbook_ref().table("Table2").unwrap().unwrap();
            assert_eq!(part.table().column_names(), ["Cost", "Cost2"]);
            assert_eq!(part.table().auto_filter_range.as_deref(), Some("H1:I3"));
            assert!(package.workbook_ref().table("Sales").unwrap().is_some());
        }
    }
}

#[test]
fn dump_replays_table_after_its_cells_and_preserves_undo() {
    use crate::BatchMode;
    use litchi_core::FileFormat;
    let source = crate::create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1", props! {Key::wire("name")=>"Data"})
        .unwrap()
        .set("/Data/B2", props! {Key::wire("value")=>5})
        .unwrap();
    let book = source
        .apply(add(props! {
            Key::wire("name")=>"Results",Key::wire("range")=>"A1:B3",
            Key::wire("columns")=>"Name,Qty",Key::wire("tableStyle")=>"light3",
            Key::wire("totalsRow")=>true,Key::wire("totalsRowFunction")=>"none,sum"
        }))
        .unwrap()
        .into_file();
    let dump = book.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    let item = dump.items().last().unwrap();
    assert_eq!(item.kind.as_deref(), Some("table"));
    let blank = crate::create(FileFormat::Xlsx).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    assert_eq!(
        replay
            .patch()
            .inverse()
            .apply(replay.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
}

#[test]
fn warnings_name_the_caller_key_in_either_order() {
    use crate::{BatchMode, ItemResult};
    let file = crate::open_bytes(kitchen()).unwrap();
    for (k, v) in [
        ("DiSplayName", "Conflict"),
        ("totalsRowFUNCTION", "sum"),
        ("unknownKey", "1"),
    ] {
        for reverse in [false, true] {
            let mut pairs = [(Key::wire("name"), "Orders"), (Key::wire(k), v)];
            if reverse {
                pairs.reverse();
            }
            let mut props = Props::new().with(Key::wire("range"), "G1:G4");
            for (key, value) in pairs {
                props.push(key, value);
            }
            let item = add(props);
            assert_eq!(file.apply(&item).unwrap_err().property_wire(), Some(k));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let opt = Options::new().unsupported(Unsupported::Warn).mode(mode);
                let single = file.apply_with(&item, &opt).unwrap();
                let batch = file.batch_with(std::slice::from_ref(&item), &opt).unwrap();
                let ItemResult::Applied(result) = &batch.value()[0] else {
                    panic!("table creation failed")
                };
                assert_eq!(result.warnings[0].property_wire(), Some(k));
                assert_eq!(single.value().warnings[0].property_wire(), Some(k));
                assert_eq!(
                    single.file().to_bytes().unwrap(),
                    batch.file().to_bytes().unwrap()
                );
                assert!(batch.file().get("/table[@name=Orders]").is_ok());
            }
        }
    }
}

#[test]
fn comma_heading_and_custom_total_reuse_the_source_cells() {
    let data = small_sheet(
        "Data",
        r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Cost, EUR</t></is></c></row><row r="2"><c r="A2"><v>4</v></c></row><row r="3"><c r="A3"><f>SUM(A2:A2)</f><v>4</v></c></row>"#,
    );
    let source = crate::open_bytes(workbook(&[data], "", STRINGS, &styles())).unwrap();
    let book = source
        .apply(add(props! {
            Key::wire("ref")=>"A1:A3", Key::wire("totalRow")=>true,
            Key::wire("totalsRowFunction")=>"custom"
        }))
        .unwrap()
        .into_file();
    let dump = book.dump().unwrap();
    let replay = crate::create(litchi_core::FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), crate::BatchMode::Atomic)
        .unwrap();
    for file in [&book, replay.file()] {
        let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let (_, part) = package.workbook_ref().table("Table1").unwrap().unwrap();
        let column = &part.table().columns[0];
        assert_eq!(column.name, "Cost, EUR");
        assert_eq!(
            column.totals_row_formula.as_ref().unwrap().text,
            "SUM(A2:A2)"
        );
    }
}

#[test]
fn no_op_after_add_retains_the_new_table_and_the_original_inverse() {
    let file = crate::open_bytes(kitchen()).unwrap();
    let add = add(
        props! {Key::wire("ref")=>"K1:L4",Key::wire("showHeader")=>false, Key::wire("style")=>"none"},
    );
    let mut set = BatchItem::new("set");
    set.path = Some("/Data/table[2]".into());
    set.props = Some(
        Props::new()
            .with(Key::wire("showHeader"), false)
            .with(Key::wire("bandRows"), true),
    );
    let mut opposite = set.clone();
    opposite.props = Some(Props::new().with(Key::wire("bandRows"), false));
    let after = file.apply(&add).unwrap().into_file();
    let same = after.apply(&set).unwrap();
    assert!(!same.value().changed);
    assert_eq!(after.to_bytes().unwrap(), same.file().to_bytes().unwrap());
    let batch = file
        .batch(&[add, set.clone(), opposite, set], crate::BatchMode::Atomic)
        .unwrap();
    assert!(
        batch
            .file()
            .get("/Data/table[2]")
            .unwrap()
            .view()
            .format()
            .unwrap()
            .any(|p| p.key() == "bandedRows" && p.to_string() == "true")
    );
    assert_eq!(
        batch
            .patch()
            .inverse()
            .apply(batch.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}
