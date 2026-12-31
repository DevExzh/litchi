//! Cell and worksheet edits around BIFF8 ListObjects.
#![cfg(feature = "xls")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props, create, open_bytes};

const TABLE: &str = "/Sheet1/table[1]";

fn book() -> File {
    create(FileFormat::Xls)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("ref"), "A1:B4")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("columns"), "Item,Qty"),
        )
        .unwrap()
        .file
}

fn read(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn a_defined_name_cannot_shadow_a_table() {
    let file = book();
    assert_eq!(read(&file, TABLE, "name"), "Sales");
    let name = |s: &'static str| {
        NewNode::wire("namedrange")
            .prop(Key::wire("NaMe"), s)
            .prop(Key::wire("ref"), "Sheet1!$A$1")
    };
    let e = file.add("/", name("sales")).unwrap_err();
    assert_eq!(e.code(), Code::UnsupportedProperty);
    assert_eq!(e.property_wire(), Some("NaMe"));
    let file = file.add("/", name("Other")).unwrap();
    let e = file
        .set("/namedrange[1]", Props::from_wire([("NaMe", "SALES")]))
        .unwrap_err();
    assert_eq!(e.property_wire(), Some("NaMe"));
}

#[test]
fn numeric_cells_become_text_when_the_table_is_created() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .import(
            "/Sheet1",
            b"2020,2021\n",
            &litchi_ops::import::Options::csv(),
        )
        .unwrap();
    for explicit in [false, true] {
        let mut add = NewNode::wire("table").prop(Key::wire("ref"), "A1:B3");
        if explicit {
            add = add.prop(Key::wire("columns"), "2020,2021");
        }
        let result = file.file().add("/Sheet1", add).unwrap();
        assert_eq!(read(&result, TABLE, "columns"), "2020,2021");
        assert_eq!(read(&result, "/Sheet1/B1", "type"), "SharedString");
    }
}

#[test]
fn overlapping_sheet_filter_does_not_break_replay() {
    let src =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xls");
    let package = litchi_xls::Package::from_bytes(src).unwrap();
    // Reproduce an older workbook where the sheet filter was installed first.
    let table = &package
        .reader_ref()
        .unwrap()
        .xls_worksheet(0)
        .unwrap()
        .list_objects()[0];
    let mut edit = package.edit_sheet_features().unwrap();
    edit.change_table(1, Some(table), None).unwrap();
    edit.set_auto_filter(1, Some(litchi_xls::sheet_features::Area::new(0, 0, 4, 4)))
        .unwrap();
    edit.change_table(1, None, Some(table)).unwrap();
    let book = open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    let dump = book.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(read(replay.file(), "/sheet[2]", "autoFilter"), "A1:E5");
    }
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.message().contains("table") && e.message().contains("filter"))
    );
}

#[test]
fn sheet_filter_cannot_cover_an_existing_table() {
    let file = book();
    let e = file
        .set("/Sheet1", Props::from_wire([("autoFilter", "A1:C5")]))
        .unwrap_err();
    assert_eq!(e.property_wire(), Some("autoFilter"));
    let e = file
        .add(
            "/Sheet1",
            NewNode::wire("autofilter").prop(Key::wire("range"), "A1:B4"),
        )
        .unwrap_err();
    assert_eq!(e.property_wire(), Some("range"));
}

#[test]
fn header_writes_update_the_column_and_undo() {
    let file = book();
    for value in ["Menge", "5"] {
        let commit = file
            .edit(|e| e.set("/Sheet1/B1", Props::from_wire([("value", value)])))
            .unwrap();
        let result = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        assert_eq!(read(&result, TABLE, "columns"), format!("Item,{value}"));
        assert_eq!(read(&result, "/Sheet1/B1", "type"), "SharedString");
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
}

#[test]
fn headers_reject_duplicate_empty_and_formula_cells() {
    let file = book();
    for (key, v, msg) in [
        (
            "VaLuE",
            "item",
            "another column of the table already has this name",
        ),
        ("value", "", "a table heading cannot be empty"),
        (
            "foRmula",
            "1+1",
            "a table heading is text and cannot hold a formula",
        ),
    ] {
        let e = file
            .set("/Sheet1/B1", Props::from_wire([(key, v)]))
            .unwrap_err();
        assert_eq!(e.code(), Code::UnsupportedProperty);
        assert_eq!(e.property_wire(), Some(key));
        assert!(e.message().contains(msg), "{e}");
    }
    assert!(file.remove("/Sheet1/B1").is_err());
}

#[test]
fn find_import_and_batch_follow_table_headers() {
    let file = book();
    let renamed = file
        .set(
            "/",
            Props::from_wire([("find", "Qty"), ("replace", "Menge")]),
        )
        .unwrap();
    assert_eq!(read(&renamed, TABLE, "columns"), "Item,Menge");
    let imported = file
        .import(
            "/Sheet1",
            b"Year,2025\n",
            &litchi_ops::import::Options::csv(),
        )
        .unwrap();
    assert_eq!(read(imported.file(), TABLE, "columns"), "Year,2025");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items=litchi_ops::batch::from_bytes(br#"[{"command":"set","path":"/Sheet1/A1","props":{"value":"Part"}},{"command":"set","path":"/Sheet1/B1","props":{"value":5}}]"#,&Default::default()).unwrap();
        let result = file.batch(items, mode).unwrap();
        assert_eq!(read(result.file(), TABLE, "columns"), "Part,5");
    }
}

#[test]
fn headers_follow_text_runs_and_reject_a_late_duplicate_in_a_batch() {
    let f = book();
    let runs = r#"[{"text":"Me","bold":true},{"text":"nge","italic":true}]"#;
    let rich = f
        .set("/Sheet1/B1", Props::from_wire([("runs", runs)]))
        .unwrap();
    assert_eq!(read(&rich, TABLE, "columns"), "Item,Menge");
    let changed = rich
        .set("/Sheet1/B1/run[1]", Props::from_wire([("text", "Ra")]))
        .unwrap();
    assert_eq!(read(&changed, TABLE, "columns"), "Item,Range");
    let batch=litchi_ops::batch::from_bytes(br#"[{"command":"set","path":"/Sheet1/A1","props":{"value":"Price"}},{"command":"set","path":"/Sheet1/B1","props":{"value":"price"}}]"#,&Default::default()).unwrap();
    let error = f.batch(&batch, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    let best = f.batch(&batch, BatchMode::BestEffort).unwrap();
    assert_eq!(read(best.file(), TABLE, "columns"), "Price,Qty");
    assert_eq!(read(&f, TABLE, "columns"), "Item,Qty");
}

#[test]
fn totals_do_not_take_over_a_populated_row() {
    let file = book()
        .set("/Sheet1/B4", Props::from_wire([("value", "42")]))
        .unwrap();
    for fields in [
        [("ref", "A1:B4"), ("showTotals", "true")],
        [("showTotals", "true"), ("ref", "A1:B4")],
    ] {
        let e = file.set(TABLE, Props::from_wire(fields)).unwrap_err();
        assert_eq!(e.property_wire(), Some("showTotals"));
    }
}
#[test]
fn totals_have_the_same_formula_in_the_table_and_the_cell() {
    use litchi_xls::{ListObjectFeatureVersion, ListTotalAggregation, Package};
    let table = book()
        .set(TABLE, Props::from_wire([("totalRow", "true")]))
        .unwrap();
    for (k, v) in [
        ("value", litchi_ops::PropValue::Int(123)),
        ("formula", "SUM(B2:B4)".into()),
    ] {
        let change = table
            .edit(|e| e.set("/Sheet1/B5", Props::from_wire([(k, v)])))
            .unwrap();
        let result = change.file();
        let native = Package::from_bytes(&result.to_bytes().unwrap()).unwrap();
        let grid = native.reader_ref().unwrap().xls_worksheet(0).unwrap();
        let list = &grid.list_objects()[0];
        assert_eq!(list.feature_version(), ListObjectFeatureVersion::Feature12);
        let column = &list.columns()[1];
        assert_eq!(column.total_aggregation(), ListTotalAggregation::Custom);
        assert_eq!(
            column.total_formula_tokens(),
            grid.get_cell(4, 1).unwrap().formula_bytes()
        );
        if k == "value" {
            assert_eq!(
                result
                    .get("/Sheet1/B5")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("123")
            );
        }
        let named = result
            .set(TABLE, Props::from_wire([("name", "Renamed")]))
            .unwrap();
        let stored = Package::from_bytes(&named.to_bytes().unwrap()).unwrap();
        assert_eq!(
            &stored
                .reader_ref()
                .unwrap()
                .xls_worksheet(0)
                .unwrap()
                .list_objects()[0]
                .columns()[1],
            column
        );
        assert_eq!(
            change
                .patch()
                .inverse()
                .apply(result)
                .unwrap()
                .to_bytes()
                .unwrap(),
            table.to_bytes().unwrap()
        );
    }
}

#[test]
fn totals_follow_add_import_and_subsequent_values() {
    let file = book()
        .set(TABLE, Props::from_wire([("totalRow", "true")]))
        .unwrap();
    let add = file
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "B5")
                .prop(Key::wire("value"), -3.5),
        )
        .unwrap();
    assert_eq!(
        add.get("/Sheet1/B5")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("-3.5")
    );
    let imported = file
        .import(
            "/Sheet1/A5",
            b"Total,21\n",
            &litchi_ops::import::Options::csv(),
        )
        .unwrap();
    let before = imported.file().to_bytes().unwrap();
    let equal = imported
        .file()
        .set("/Sheet1/B5", Props::from_wire([("value", 21)]))
        .unwrap();
    assert_eq!(equal.to_bytes().unwrap(), before);
    let changed = equal
        .set("/Sheet1/B5", Props::from_wire([("value", "text")]))
        .unwrap();
    let package = litchi_xls::Package::from_bytes(&changed.to_bytes().unwrap()).unwrap();
    let grid = package.reader_ref().unwrap().xls_worksheet(0).unwrap();
    assert!(
        grid.list_objects()[0].columns()[1]
            .total_formula_tokens()
            .is_none()
    );
}

#[test]
fn replay_preserves_populated_totals() {
    for (key, v) in [
        ("value", litchi_ops::PropValue::from("Total")),
        ("value", 42.into()),
        ("formula", "SUM(B2:B4)".into()),
    ] {
        let file = book()
            .set(TABLE, Props::from_wire([("totalRow", "true")]))
            .unwrap()
            .set("/Sheet1/B5", Props::from_wire([(key, v)]))
            .unwrap();
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(read(replay.file(), TABLE, "totalRow"), "true");
            assert_eq!(read(replay.file(), TABLE, "ref"), "A1:B5");
            let value = |f: &File| {
                f.get("/Sheet1/B5")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .map(|s| s.into_owned())
            };
            assert_eq!(value(replay.file()), value(&file));
            if key == "formula" {
                assert_eq!(
                    read(replay.file(), "/Sheet1/B5", "formula"),
                    read(&file, "/Sheet1/B5", "formula")
                );
            }
        }
    }
}

#[test]
fn filter_range_refusal_identifies_the_range_when_criteria_are_present() {
    let file = book()
        .set("/Sheet1", Props::from_wire([("autoFilter", "F1:H4")]))
        .unwrap();
    for pair in [
        [("rAnge", "A1:C4"), ("criteria0.equals", "5")],
        [("criteria0.equals", "5"), ("rAnge", "A1:C4")],
    ] {
        let err = file
            .set("/Sheet1/autofilter", Props::from_wire(pair))
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("rAnge"));
    }
}

#[test]
fn a_range_change_cannot_detach_a_totals_formula() {
    let file = book()
        .set(TABLE, Props::from_wire([("totalRow", "true")]))
        .unwrap()
        .set("/Sheet1/B5", Props::from_wire([("formula", "SUM(B2:B4)")]))
        .unwrap();
    let error = file
        .set(TABLE, Props::from_wire([("rAnge", "A1:B7")]))
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("rAnge"));
}

#[test]
fn table_and_defined_name_collisions_use_the_same_case_folding_in_both_orders() {
    let file = create(FileFormat::Xls)
        .unwrap()
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Straße")
                .prop(Key::wire("ref"), "Sheet1!$A$1"),
        )
        .unwrap();
    let error = file
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("name"), "STRASSE")
                .prop(Key::wire("ref"), "A1:B4"),
        )
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("name"));
}

#[test]
fn replay_keeps_table_positions_when_only_the_second_has_totals() {
    let file = book()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("name"), "Second")
                .prop(Key::wire("ref"), "E1:F3")
                .prop(Key::wire("totalRow"), true),
        )
        .unwrap();
    let file = file
        .set("/Sheet1/E4", Props::from_wire([("value", "Total")]))
        .unwrap();
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(read(replay.file(), TABLE, "name"), "Sales");
        assert_eq!(read(replay.file(), "/Sheet1/table[2]", "name"), "Second");
    }
}

#[test]
fn rejected_heading_edits_report_the_original_property() {
    let file = book();
    for (path, key, other) in [
        ("/Sheet1/B1", "dIsplay", ("link", "https://example.org")),
        ("/", "rEplace", ("find", "Qty")),
    ] {
        for fields in [[other, (key, "Item")], [(key, "Item"), other]] {
            let error = file.set(path, Props::from_wire(fields)).unwrap_err();
            assert_eq!(error.property_wire(), Some(key));
        }
    }
    let error = file
        .add(
            "/Sheet1/B1",
            NewNode::wire("run").prop(Key::wire("TeXt"), "x".repeat(255)),
        )
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("TeXt"));
}

#[test]
fn replacing_a_pivot_source_heading_updates_the_table_and_other_sheets() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-visual-analytics.xls")
            .to_vec(),
    )
    .unwrap();
    let edited = file
        .set(
            "/",
            Props::from_wire([("find", "Region"), ("replace", "District")]),
        )
        .unwrap();
    assert_eq!(
        read(&edited, TABLE, "columns"),
        "Date,District,Product,Revenue,Units,Status"
    );
    for path in ["/Sheet1/B1", "/Sheet3/A1"] {
        assert_eq!(
            edited.get(path).unwrap().view().text().unwrap().as_deref(),
            Some("District")
        );
    }
}

#[test]
fn shifted_and_cleared_totals_keep_the_column_and_cell_in_sync() {
    let source = book()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Src"))
        .unwrap()
        .file
        .set(TABLE, Props::from_wire([("totalRow", "true")]))
        .unwrap()
        .set(
            "/Sheet1/B5",
            Props::from_wire([("formula", "SUM(Src!B2:B4)")]),
        )
        .unwrap();
    let shifted = source
        .add(
            "/Src",
            NewNode::wire("row").at(litchi_ops::Placement::Start),
        )
        .unwrap()
        .file;
    let native = litchi_xls::Package::from_bytes(&shifted.to_bytes().unwrap()).unwrap();
    let grid = native.reader_ref().unwrap().xls_worksheet(0).unwrap();
    assert_eq!(
        grid.list_objects()[0].columns()[1].total_formula_tokens(),
        grid.get_cell(4, 1).unwrap().formula_bytes()
    );
    let cleared = shifted
        .set(TABLE, Props::from_wire([("totalRow", "false")]))
        .unwrap()
        .remove("/Sheet1/B5")
        .unwrap()
        .set(TABLE, Props::from_wire([("totalRow", "true")]))
        .unwrap();
    let native = litchi_xls::Package::from_bytes(&cleared.to_bytes().unwrap()).unwrap();
    let grid = native.reader_ref().unwrap().xls_worksheet(0).unwrap();
    assert!(
        grid.list_objects()[0].columns()[1]
            .total_formula_tokens()
            .is_none()
    );
}

#[test]
fn row_predicates_prefer_the_table_and_exclude_its_header_and_totals() {
    let file = book()
        .set(TABLE, Props::from_wire([("totalRow", "true")]))
        .unwrap()
        .set("/Sheet1/A2", Props::from_wire([("value", "Part")]))
        .unwrap()
        .set("/Sheet1/B2", Props::from_wire([("value", 4)]))
        .unwrap()
        .set("/Sheet1/A5", Props::from_wire([("value", "Part")]))
        .unwrap();
    for selector in ["row[Item=Part]", "Sheet1!row[col.qty>2 and Item=part]"] {
        let paths: Vec<_> = file
            .query(selector)
            .unwrap()
            .map(|r| r.unwrap().path().to_string())
            .collect();
        assert_eq!(paths, ["/sheet[1]/row[2]"]);
    }
    assert_eq!(file.query("row[Item=Item]").unwrap().count(), 0);
    let detected = file.remove(TABLE).unwrap();
    assert_eq!(detected.query("row[col.Qty>2]").unwrap().count(), 1);
    let existing = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-visual-analytics.xls")
            .to_vec(),
    )
    .unwrap();
    assert_eq!(existing.query("Sheet1!row[Revenue>24]").unwrap().count(), 3);
}

#[test]
fn detecting_a_height_column_keeps_row_height_queries_working() {
    let book = open_bytes(
        include_bytes!("../../../test-data/poi/test-data/spreadsheet/29942.xls").to_vec(),
    )
    .unwrap();
    for (selector, count) in [
        ("row[height>15]", 24),
        ("row[@height>15]", 24),
        ("row[col.Height>15]", 0),
    ] {
        assert_eq!(book.query(selector).unwrap().count(), count, "{selector}");
    }
}
