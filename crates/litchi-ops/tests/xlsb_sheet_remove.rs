//! Unified XLSB complete-catalog sheet removal through the public facade.
#![cfg(feature = "xlsb")]

#[path = "xlsb_sheet_remove/dependencies.rs"]
mod dependencies;
#[path = "xlsb_sheet_remove/vba.rs"]
mod vba;

use std::collections::HashSet;
use std::io::Cursor;
use std::mem::size_of;

use litchi_core::FileFormat;
use litchi_core::selector::{Path as SelectorPath, Query, Scope};
use litchi_opc::OpcPackage;
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, NewNode, OpenOptions, Props, SourceMode, create,
};
use litchi_xlsb::raw::{Encoder, Records, kind};

const FIRST: &str = "/sheet[1]";
const SECOND: &str = "/sheet[2]";
const THIRD: &str = "/sheet[3]";

fn mixed_fixture() -> Vec<u8> {
    use litchi_xlsb::builder::chart::{Anchor, Chart};
    use litchi_xlsb::builder::{self, Builder};

    let chart = Chart::bar_chart_with_cache(
        "Sales",
        "Data!$A$1:$A$2",
        &["North", "South"],
        "Data!$B$1:$B$2",
        &[42.0, 55.0],
        Anchor::new(0, 0, 10, 20),
    )
    .expect("build chart fixture");
    let mut builder = Builder::new();
    builder
        .add_chart_sheet(builder::ChartSheet::new("Sales Chart", chart))
        .expect("add chart tab");
    let mut data = builder::Worksheet::new("Data");
    data.set_cell(0, 0, "data");
    builder.add_worksheet(data);
    let mut archive = builder::Worksheet::new("Archive");
    archive.set_cell(0, 0, "archive");
    builder.add_worksheet(archive);
    let mut tail = builder::Worksheet::new("Tail");
    tail.set_cell(0, 0, "tail");
    builder.add_worksheet(tail);

    let mut output = Cursor::new(Vec::new());
    builder
        .build()
        .expect("build mixed XLSB fixture")
        .write_to(&mut output)
        .expect("serialize mixed XLSB fixture");
    output.into_inner()
}

fn two_sheet_fixture() -> Vec<u8> {
    use litchi_xlsb::builder::{self, Builder};

    let mut builder = Builder::new();
    for (name, value) in [("Visible", "visible"), ("Hidden", "hidden")] {
        let mut sheet = builder::Worksheet::new(name);
        sheet.set_cell(0, 0, value);
        builder.add_worksheet(sheet);
    }
    let mut output = Cursor::new(Vec::new());
    builder
        .build()
        .expect("build two-sheet fixture")
        .write_to(&mut output)
        .expect("serialize two-sheet fixture");
    output.into_inner()
}

fn many_sheet_fixture(count: usize) -> Vec<u8> {
    use litchi_xlsb::builder::{self, Builder};

    let mut builder = Builder::new();
    for index in 0..count {
        let mut sheet = builder::Worksheet::new(format!("S{index:02}"));
        sheet.set_cell(0, 0, format!("value-{index}"));
        builder.add_worksheet(sheet);
    }
    let mut output = Cursor::new(Vec::new());
    builder
        .build()
        .expect("build many-sheet fixture")
        .write_to(&mut output)
        .expect("serialize many-sheet fixture");
    output.into_inner()
}

fn open_owner(bytes: &[u8], eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .expect("open XLSB owner")
}

fn sheet_name(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .format()
        .unwrap_or_else(|error| panic!("read {path} properties: {error}"))
        .find(|property| property.key() == "name")
        .map(|property| property.value().to_string())
        .unwrap_or_else(|| panic!("missing sheet name at {path}"))
}

fn sheet_names(file: &File) -> Vec<String> {
    (1..)
        .map_while(|position| {
            let path = format!("/sheet[{position}]");
            file.find(&path)
                .ok()
                .flatten()
                .map(|_| sheet_name(file, &path))
        })
        .collect()
}

fn active_tab_name(bytes: &[u8]) -> String {
    let workbook = litchi_xlsb::Workbook::new(Cursor::new(bytes)).expect("open native workbook");
    let position = workbook
        .active_catalog_position()
        .expect("workbook has an active tab");
    workbook
        .sheets()
        .nth(position)
        .expect("active tab position")
        .name()
        .to_owned()
}

fn scoped_sheet_query(selector: &str) -> Query<'_> {
    Query::parse(selector)
        .expect("parse sheet selector")
        .with_scope(Scope::Path(Box::new(
            SelectorPath::parse("/").expect("root selector scope"),
        )))
}

fn sheet_parts(bytes: &[u8]) -> usize {
    let package = OpcPackage::from_bytes(bytes, litchi_opc::SourceLimits::default())
        .expect("parse XLSB package");
    package
        .iter_parts()
        .filter(|part| part.content_type() == "application/vnd.ms-excel.worksheet")
        .count()
}

fn chart_parts(bytes: &[u8]) -> usize {
    let package = OpcPackage::from_bytes(bytes, litchi_opc::SourceLimits::default())
        .expect("parse XLSB package");
    package
        .iter_parts()
        .filter(|part| part.content_type() == "application/vnd.ms-excel.chartsheet")
        .count()
}

/// Keep the chart-sheet root but remove its outgoing chart/drawing edges.
/// This models the narrow native admission case where the selected root has
/// no dependent internal relationship to dispose of; the original fixture
/// remains the refusal case for a chart-backed tab.
fn dependency_free_chart_fixture() -> Vec<u8> {
    let mut package = OpcPackage::from_bytes(&mixed_fixture(), litchi_opc::SourceLimits::default())
        .expect("parse chart package");
    let chart_sheet = package
        .iter_parts()
        .find(|part| part.content_type() == "application/vnd.ms-excel.chartsheet")
        .expect("chart sheet part")
        .partname()
        .clone();
    let mut pending = vec![chart_sheet.clone()];
    let mut owned = HashSet::new();
    while let Some(source) = pending.pop() {
        if !owned.insert(source.clone()) {
            continue;
        }
        let targets = package
            .get_part(&source)
            .expect("get chart dependency part")
            .rels()
            .iter()
            .filter(|relationship| !relationship.is_external())
            .map(|relationship| {
                relationship
                    .target_partname()
                    .expect("resolve chart dependency target")
            })
            .collect::<Vec<_>>();
        pending.extend(targets);
    }
    let (relationship_ids, original_blob) = {
        let part = package
            .get_part(&chart_sheet)
            .expect("get chart sheet part");
        (
            part.rels()
                .iter()
                .map(|relationship| relationship.r_id().to_owned())
                .collect::<Vec<_>>(),
            part.blob().to_vec(),
        )
    };
    let mut rewritten_blob = Vec::new();
    {
        let mut writer = Encoder::new(&mut rewritten_blob, litchi_xlsb::raw::Limits::DEFAULT);
        for record in Records::new(&original_blob, litchi_xlsb::raw::Limits::DEFAULT) {
            let record = record.expect("read chart sheet record");
            if record.kind() != kind::DRAWING {
                writer
                    .write_record(record.kind(), record.payload())
                    .expect("rewrite chart sheet record");
            }
        }
    }
    let part = package
        .get_part_mut(&chart_sheet)
        .expect("get mutable chart sheet part");
    part.set_blob(rewritten_blob);
    for relationship_id in relationship_ids {
        part.rels_mut().remove(&relationship_id);
    }
    owned.remove(&chart_sheet);
    for part in owned {
        package.remove_part(&part);
    }
    let mut output = Cursor::new(Vec::new());
    package
        .write_to(&mut output)
        .expect("serialize dependency-free chart package");
    output.into_inner()
}

fn part(bytes: &[u8], name: &str) -> Vec<u8> {
    litchi_xlsb::Package::from_bytes(bytes)
        .unwrap()
        .opc_package()
        .get_part(&litchi_opc::PackURI::new(name).unwrap())
        .unwrap()
        .blob()
        .to_vec()
}

fn check_batch(source: &File, item: BatchItem<'static>, mode: BatchMode, expected: &[u8]) {
    let commit = source.batch([item], mode).unwrap();
    assert_eq!(commit.file().to_bytes().unwrap(), expected);
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), source.to_bytes().unwrap());
}

fn remove_batch(path: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    item
}

#[test]
fn chart_tabs_remove_with_or_without_their_owned_drawing() {
    for eager in [false, true] {
        let source_bytes = mixed_fixture();
        let source = open_owner(&source_bytes, eager);
        assert_eq!(
            sheet_names(&source),
            ["Sales Chart", "Data", "Archive", "Tail"]
        );
        let before = source.to_bytes().expect("publish source");

        let removed = source.remove(FIRST).unwrap();
        assert_eq!(sheet_names(&removed), ["Data", "Archive", "Tail"]);
        assert_eq!(chart_parts(&removed.to_bytes().unwrap()), 0);
        assert_eq!(source.to_bytes().unwrap(), before);
        assert_eq!(sheet_parts(&source_bytes), 3);
        assert_eq!(chart_parts(&source_bytes), 1);

        let dependency_free = dependency_free_chart_fixture();
        let source = open_owner(&dependency_free, eager);
        let removed = source
            .remove(FIRST)
            .expect("remove dependency-free chart root");
        assert_eq!(sheet_names(&removed), ["Data", "Archive", "Tail"]);
        let removed_bytes = removed.to_bytes().expect("publish removal");
        assert_eq!(sheet_parts(&removed_bytes), 3);
        assert_eq!(chart_parts(&removed_bytes), 0);
    }
}

#[test]
fn homogeneous_sheet_query_removes_source_ordinals_in_one_commit() {
    let selector = scoped_sheet_query("sheet[name=Archive or name=Tail]");
    for eager in [false, true] {
        let source = open_owner(&mixed_fixture(), eager);
        let commit = source
            .edit(|edit| edit.remove(selector.clone()))
            .expect("remove query-selected sheets");
        assert_eq!(sheet_names(commit.file()), ["Sales Chart", "Data"]);
        assert_eq!(commit.diagnostics().operations(), 1);
        assert_eq!(commit.diagnostics().commits(), 1);
        let reopened = open_owner(
            &commit.file().to_bytes().expect("publish query removal"),
            eager,
        );
        assert_eq!(sheet_names(&reopened), ["Sales Chart", "Data"]);
    }
}

#[test]
fn sheet_removal_history_charge_counts_all_source_positions() {
    let selected_names = (0..17)
        .map(|index| format!("name=S{index:02}"))
        .collect::<Vec<_>>();
    let selector_text = format!("sheet[{}]", selected_names.join(" or "));
    let selector = scoped_sheet_query(&selector_text);
    let source = open_owner(&many_sheet_fixture(20), false);
    let before = source.to_bytes().expect("publish many-sheet source");
    let committed = source
        .edit(|edit| edit.remove(selector.clone()))
        .expect("remove seventeen source tabs");
    let after = committed
        .file()
        .to_bytes()
        .expect("publish many-sheet removal");
    let encoded_remove = 9usize + 17usize * size_of::<u64>();
    let exact_charge = before
        .len()
        .checked_add(after.len())
        .and_then(|bytes| bytes.checked_add(encoded_remove + 32))
        .expect("history charge");
    assert_eq!(committed.diagnostics().snapshot_bytes(), exact_charge);
    assert_eq!(committed.diagnostics().leaf_operations(), 1);

    let bound = exact_charge.checked_sub(1).expect("nonzero history charge");
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(bound)
        .expect("snapshot bound")
        .build()
        .expect("semantic limits");
    let error = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| edit.remove(selector),
        )
        .expect_err("exact history charge must enforce the bound");
    assert_eq!(error.code(), Code::LimitExceeded);
}

#[test]
fn removal_preserves_active_identity_and_rejects_last_visible_tab() {
    for eager in [false, true] {
        let source = open_owner(&dependency_free_chart_fixture(), eager);
        let active = active_tab_name(&source.to_bytes().expect("publish source"));
        let removed = source.remove(FIRST).expect("remove active chart tab");
        let next_active = active_tab_name(&removed.to_bytes().expect("publish result"));
        assert_ne!(next_active, "Sales Chart");
        if active == "Sales Chart" {
            assert_eq!(next_active, "Data");
        } else {
            assert_eq!(next_active, active);
        }

        let hidden = open_owner(&two_sheet_fixture(), eager)
            .set(
                SECOND,
                Props::new().with(litchi_ops::Key::wire("visibility"), "hidden"),
            )
            .expect("hide second tab");
        let hidden_before = hidden.to_bytes().expect("publish hidden workbook");
        let error = hidden
            .remove(FIRST)
            .expect_err("cannot remove last visible tab");
        assert_eq!(error.code(), Code::InvalidArgument);
        assert_eq!(
            hidden
                .to_bytes()
                .expect("publish unchanged hidden workbook"),
            hidden_before
        );
    }
}

#[test]
fn empty_sheet_query_and_mixed_queries_are_atomic_refusals() {
    let source = open_owner(&mixed_fixture(), false);
    let before = source.to_bytes().expect("publish source");
    let empty = source
        .remove(scoped_sheet_query("sheet[name=Missing]"))
        .expect_err("empty sheet query");
    assert_eq!(empty.code(), Code::ZeroMatches);
    assert_eq!(source.to_bytes().expect("source after empty query"), before);

    let mixed = source
        .remove(scoped_sheet_query("sheet, sheet > cell"))
        .expect_err("mixed sheet and cell query");
    assert_eq!(mixed.code(), Code::UnsupportedElement);

    let error = source
        .batch(
            [remove_batch(THIRD), remove_batch("/sheet[99]")],
            BatchMode::Atomic,
        )
        .expect_err("atomic removal batch");
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.code(), Code::PathNotFound);
    assert_eq!(source.to_bytes().expect("atomic source unchanged"), before);
}

#[test]
fn mixed_set_add_remove_move_commits_or_rolls_back_as_one_transaction() {
    let source = open_owner(&mixed_fixture(), false);
    let committed = source
        .edit(|edit| {
            edit.set(
                SECOND,
                Props::new().with(litchi_ops::Key::wire("name"), "Input"),
            )?;
            edit.add(
                "/",
                NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Added"),
            )?;
            edit.remove(THIRD)?;
            edit.move_to("/sheet[4]", litchi_ops::Placement::End)
        })
        .expect("mixed set/add/remove/move");
    assert_eq!(
        sheet_names(committed.file()),
        ["Sales Chart", "Input", "Tail", "Added"]
    );

    let before = source.to_bytes().expect("publish source");
    let error = source
        .edit(|edit| {
            edit.remove(THIRD)?;
            edit.remove("/sheet[99]")
        })
        .expect_err("failing mixed removal transaction");
    assert_eq!(error.code(), Code::PathNotFound);
    assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
}

#[test]
fn removal_honors_expanded_and_staged_limits_before_native_materialization() {
    let source = open_owner(&mixed_fixture(), false);
    let limits = SemanticLimits::builder()
        .max_expanded_targets(1)
        .expect("expanded limit")
        .max_staged_bytes(1)
        .expect("staged limit")
        .build()
        .expect("limits");
    let error = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| edit.remove(scoped_sheet_query("sheet[name=Data or name=Tail]")),
        )
        .expect_err("sheet removal limits");
    assert_eq!(error.code(), Code::LimitExceeded);
}

#[test]
fn created_workbook_can_add_remove_save_and_reopen() {
    let created = create(FileFormat::Xlsb).expect("create XLSB workbook");
    let added = created
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Added"),
        )
        .expect("add worksheet");
    let removed = added
        .file
        .remove(added.path)
        .expect("remove added worksheet");
    let bytes = removed.to_bytes().expect("publish removal");
    let reopened = open_owner(&bytes, true);
    assert!(
        reopened
            .find("/sheet[1]")
            .expect("find surviving sheet")
            .is_some()
    );
}

#[test]
fn excel_calculation_order_is_discarded_for_each_catalog_edit_and_formula_deletion() {
    use litchi_ops::batch;
    use litchi_xlsb::cell_values::Reference;

    let bytes = include_bytes!("../../../test-data/ooxml/xlsb/sample.xlsb");
    let items = batch::from_bytes(
        br#"[
        {"command":"add","parent":"/","type":"sheet","props":{"name":"Added"}},
        {"command":"move","path":"/sheet[1]","after":"/sheet[3]"},
        {"command":"swap","path":"/sheet[1]","path2":"/sheet[3]"},
        {"command":"remove","path":"/sheet[3]"},
        {"command":"remove","path":"Sheet1!B10"}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let orders = [
        &["Sheet1", "rich test", "Sheet3", "Added"][..],
        &["rich test", "Sheet3", "Sheet1"],
        &["Sheet3", "rich test", "Sheet1"],
        &["Sheet1", "rich test"],
        &["Sheet1", "rich test", "Sheet3"],
    ];
    for eager in [false, true] {
        let file = open_owner(bytes, eager);
        let before = file.to_bytes().unwrap();
        for (item, expected) in items.iter().zip(orders) {
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file.batch([item], mode).unwrap();
                let after = commit.file().to_bytes().unwrap();
                assert_eq!(sheet_names(&open_owner(&after, eager)), expected);
                let package = litchi_xlsb::Package::from_bytes(&after).unwrap();
                assert!(!package.calculation_chain().unwrap().is_present());
                let sheet = expected.iter().position(|name| *name == "Sheet1").unwrap();
                let cells = package.workbook().unwrap().cell_values(sheet).unwrap();
                assert_eq!(
                    cells.cell(Reference::new(9, 1).unwrap()).unwrap().is_none(),
                    item.path.as_deref() == Some("Sheet1!B10")
                );
                let undo = commit.patch().inverse().apply(commit.file()).unwrap();
                assert_eq!(undo.to_bytes().unwrap(), before);
            }
        }
    }
}

#[test]
fn sheet_removal_collects_its_comments_and_vml() {
    let bytes = include_bytes!("../../../test-data/ooxml/xlsb/comments.xlsb");
    let file = open_owner(bytes, false);
    let removed = file.remove(FIRST).unwrap().to_bytes().unwrap();
    let package = litchi_xlsb::Package::from_bytes(&removed).unwrap();
    assert_eq!(
        sheet_names(&open_owner(&removed, false)),
        ["Sheet2", "Sheet3"]
    );
    for name in ["/xl/comments1.bin", "/xl/drawings/vmlDrawing1.vml"] {
        assert!(
            package
                .opc_package()
                .part_metadata(&litchi_opc::PackURI::new(name).unwrap())
                .is_none()
        );
    }
}

#[test]
fn excel_groups_worksheet_and_chart_titles_independently_of_tab_order() {
    use litchi_ops::batch;
    let bytes = include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
    );
    let items = batch::from_bytes(
        br#"[
            {"command":"add","parent":"/","type":"sheet","before":"/sheet[2]","props":{"name":"Added"}},
            {"command":"move","path":"/sheet[3]","before":"/sheet[2]"},
            {"command":"swap","path":"/sheet[2]","path2":"/sheet[3]"},
            {"command":"set","path":"/sheet[2]","props":{"name":"Input"}},
            {"command":"move","path":"/sheet[1]","after":"/sheet[3]"},
            {"command":"remove","path":"/sheet[3]"},
            {"command":"remove","path":"/sheet[2]"},
            {"command":"remove","path":"/sheet[1]"}
        ]"#,
        &batch::SourceLimits::default(),
    ).unwrap();
    let chart = "Sales chart";
    let orders: &[&[&str]] = &[
        &[chart, "Added", "Sheet1", "Sheet2"],
        &[chart, "Sheet2", "Sheet1"],
        &[chart, "Sheet2", "Sheet1"],
        &[chart, "Input", "Sheet2"],
        &["Sheet1", "Sheet2", chart],
        &[chart, "Sheet1"],
        &[chart, "Sheet2"],
        &["Sheet1", "Sheet2"],
    ];
    let part = |name: &str| litchi_opc::PackURI::new(name).unwrap();
    for eager in [false, true] {
        let source = open_owner(bytes, eager);
        let removed = source.remove(SECOND).unwrap();
        assert!(
            removed
                .get("/Sheet2/B4")
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == "formula" && p.value().to_string() == "SUM(#REF!)")
        );
        for (item, &expected) in items.iter().zip(orders) {
            let file = &source;
            let original = file.to_bytes().unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file
                    .batch([item], mode)
                    .unwrap_or_else(|e| panic!("{expected:?}: {e}"));
                let saved = commit.file().to_bytes().unwrap();
                let reopened = open_owner(&saved, eager);
                assert_eq!(sheet_names(&reopened), expected);
                let package = litchi_xlsb::Package::from_bytes(&saved).unwrap();
                let opc = package.opc_package();
                let xml =
                    |name| std::str::from_utf8(opc.get_part(&part(name)).unwrap().blob()).unwrap();
                let app = xml("/docProps/app.xml");
                let mut titles = expected.to_vec();
                titles.sort_by_key(|&name| name == chart);
                let actual = app
                    .split_once("<TitlesOfParts>")
                    .unwrap()
                    .1
                    .split("<vt:lpstr>")
                    .skip(1)
                    .map(|s| s.split('<').next().unwrap())
                    .collect::<Vec<_>>();
                assert_eq!(actual, titles);
                let n = expected.len() - usize::from(expected.contains(&chart));
                assert!(app.contains(&format!("<vt:i4>{n}</vt:i4>")));
                assert_eq!(app.contains(">Charts<"), expected.contains(&chart));
                let chart_path = "/xl/charts/chart1.xml";
                if !expected.contains(&chart) {
                    for name in [
                        chart_path,
                        "/xl/charts/style1.xml",
                        "/xl/charts/colors1.xml",
                        "/xl/chartsheets/sheet1.bin",
                        "/xl/drawings/drawing1.xml",
                    ] {
                        assert!(opc.part_metadata(&part(name)).is_none(), "{name}");
                    }
                } else if expected.contains(&"Input") {
                    assert!(xml(chart_path).contains(">Input!$B$1<"));
                } else if !expected.contains(&"Sheet1") {
                    let data = xml(chart_path);
                    assert_eq!(data.matches("<c:f>#REF!</c:f>").count(), 9);
                    assert!(data.contains("<c:v>#REF!</c:v>") && data.contains("<c:v>1</c:v>"));
                    assert!(!data.contains("Apples"));
                }
                let undo = commit.patch().inverse().apply(commit.file()).unwrap();
                assert_eq!(undo.to_bytes().unwrap(), original);
            }
        }
    }
}

#[test]
fn pivot_chart_titles_follow_worksheet_order() {
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-pivot-controls.xlsb");
    let file = open_owner(bytes, false);
    let moved = file.move_to(FIRST, litchi_ops::Placement::End).unwrap();
    let swapped = moved.swap(FIRST, SECOND).unwrap();
    let added = swapped
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Added"),
        )
        .unwrap()
        .file;
    assert_eq!(
        sheet_names(&added),
        ["Sheet1", "Sheet2", "Sheet3", "PivotChart007", "Added"]
    );
}

#[test]
fn excel_formulas_retain_deleted_sheet_addresses_after_reopen() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xlsb");
    for eager in [false, true] {
        let file = open_owner(bytes, eager);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch([remove_batch(SECOND)], mode).unwrap();
            let reopened = open_owner(&commit.file().to_bytes().unwrap(), eager);
            for (cell, expected) in [("C4", "#REF!$B$2"), ("C5", "Source_B_015!$B$2")] {
                let path = format!("Consolidated_015!{cell}");
                let node = reopened.get(&path).unwrap();
                let formula = node
                    .view()
                    .format()
                    .unwrap()
                    .find(|p| p.key() == "formula")
                    .unwrap();
                assert_eq!(formula.to_string(), expected);
            }
            let undo = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), file.to_bytes().unwrap());
            let dump = reopened.dump().unwrap();
            create(FileFormat::Xlsb)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
        }
    }
}

#[test]
fn deleting_a_query_backed_table_sheet_keeps_the_other_query_and_connections() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-connections.xlsb");
    let source = litchi_xlsb::Package::from_bytes(bytes).unwrap();
    for eager in [false, true] {
        let file = open_owner(bytes, eager);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch([remove_batch(FIRST)], mode).unwrap();
            let saved = commit.file().to_bytes().unwrap();
            let after = litchi_xlsb::Package::from_bytes(&saved).unwrap();
            let opc = after.opc_package();
            for name in ["/xl/tables/table1.bin", "/xl/queryTables/queryTable1.bin"] {
                assert!(
                    opc.part_metadata(&litchi_opc::PackURI::new(name).unwrap())
                        .is_none()
                );
            }
            for name in [
                "/xl/connections.bin",
                "/xl/queryTables/queryTable2.bin",
                "/customXml/item1.xml",
            ] {
                let uri = litchi_opc::PackURI::new(name).unwrap();
                assert_eq!(
                    opc.get_part(&uri).unwrap().blob(),
                    source.opc_package().get_part(&uri).unwrap().blob()
                );
            }
            let reopened = open_owner(&saved, eager);
            assert_eq!(sheet_names(&reopened), ["Sheet1"]);
            create(FileFormat::Xlsb)
                .unwrap()
                .batch(reopened.dump().unwrap().items(), mode)
                .unwrap();
            let undo = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), file.to_bytes().unwrap());
        }
    }
}

#[test]
fn deleting_a_standalone_text_query_rebinds_the_surviving_table_query() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-connections.xlsb");
    let source = litchi_xlsb::Package::from_bytes(bytes).unwrap();
    let binding = litchi_opc::PackURI::new("/xl/queryTables/queryTable1.bin").unwrap();
    let mut expected = source
        .opc_package()
        .get_part(&binding)
        .unwrap()
        .blob()
        .to_vec();
    // BrtBeginQsi follows the query's identifier. Only dwConnID changes.
    let mut records = Records::new(&expected, Default::default());
    while let Some(item) = records.next() {
        let record = item.unwrap();
        if record.kind().get() == 0x01bf {
            let offset = records.offset() - record.len() + 6;
            assert_eq!(expected[offset], 2);
            expected[offset] = 1;
            break;
        }
    }
    for eager in [false, true] {
        let file = open_owner(bytes, eager);
        let single = file.remove(SECOND).unwrap().to_bytes().unwrap();
        let after = litchi_xlsb::Package::from_bytes(&single).unwrap();
        let opc = after.opc_package();
        assert_eq!(opc.get_part(&binding).unwrap().blob(), expected);
        assert!(
            opc.part_metadata(
                &litchi_opc::PackURI::new("/xl/queryTables/queryTable2.bin").unwrap()
            )
            .is_none()
        );
        let connections = after.workbook().unwrap().connections().unwrap();
        assert_eq!(connections.connections.len(), 1);
        assert_eq!(connections.connections[0].connection_id, 1);
        assert_eq!(
            connections.connections[0].name,
            source
                .workbook()
                .unwrap()
                .connections()
                .unwrap()
                .by_id(2)
                .unwrap()
                .name
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch([remove_batch(SECOND)], mode).unwrap();
            assert_eq!(commit.file().to_bytes().unwrap(), single);
            let undo = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn sheet_dependency_refusals_explain_the_excel_operation() {
    let revisions =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsb");
    let file = open_owner(revisions, false);
    let error = file
        .add("/", NewNode::wire("sheet").at(litchi_ops::Placement::Start))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(error.message().contains("revision tracking"), "{error}");
    let error = file.remove(SECOND).unwrap_err();
    assert!(error.message().contains("revision tracking"), "{error}");
    assert_eq!(file.to_bytes().unwrap(), revisions);
}

#[test]
fn rename_the_only_chart_then_insert_a_worksheet() {
    let bytes = include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
    );
    let source = open_owner(bytes, false);
    let chart = source.remove(THIRD).unwrap().remove(SECOND).unwrap();
    assert_eq!(sheet_names(&chart), ["Sales chart"]);
    let renamed = chart
        .set(
            FIRST,
            Props::new().with(litchi_ops::Key::wire("name"), "Sales"),
        )
        .unwrap();
    let added = renamed
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Data"),
        )
        .unwrap()
        .file;
    assert_eq!(sheet_names(&added), ["Sales", "Data"]);
    assert_eq!(active_tab_name(&added.to_bytes().unwrap()), "Sales");
    let again = added.remove(SECOND).unwrap();
    assert_eq!(sheet_names(&again), ["Sales"]);
}

#[test]
fn a_chart_sheet_can_go_beside_shared_and_array_formulas() {
    use litchi_xlsb::builder::chart::{Anchor, Chart};
    use litchi_xlsb::builder::{Builder, ChartSheet, Worksheet};
    let mut data = Worksheet::new("Data");
    data.set_shared_formula(0, 2, 1, 2, "B1+1").unwrap();
    data.set_array_formula(0, 3, 1, 3, "B1:B2*2").unwrap();
    let mut b = Builder::new();
    b.add_worksheet(data);
    let chart = Chart::bar_chart_with_cache(
        "Plot",
        "Data!$A$1:$A$2",
        &["a", "b"],
        "Data!$B$1:$B$2",
        &[1., 2.],
        Anchor::new(0, 0, 10, 20),
    )
    .unwrap();
    b.add_chart_sheet(ChartSheet::new("Plot", chart)).unwrap();
    let bytes = b.build().unwrap().to_bytes().unwrap();
    let file = open_owner(&bytes, false);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = file.batch([remove_batch("/Plot")], mode).unwrap();
        assert_eq!(sheet_names(edit.file()), ["Data"]);
        let after = edit.file().to_bytes().unwrap();
        assert_eq!(
            part(&bytes, "/xl/worksheets/sheet1.bin"),
            part(&after, "/xl/worksheets/sheet1.bin")
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}
