//! Unified XLSB worksheet-tab creation through the public facade.
#![cfg(feature = "xlsb")]

use std::io::Cursor;

use litchi_core::{FileFormat, Position};
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, NewNode, OpenOptions, Placement, Props, SourceMode, create,
    props,
};

fn fixture() -> Vec<u8> {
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

fn order(file: &File) -> [String; 4] {
    [
        sheet_name(file, "/sheet[1]"),
        sheet_name(file, "/sheet[2]"),
        sheet_name(file, "/sheet[3]"),
        sheet_name(file, "/sheet[4]"),
    ]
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

#[test]
fn add_supports_complete_catalog_placements_for_source_and_eager_owners() {
    for eager in [false, true] {
        let source = open_owner(&fixture(), eager);
        for (placement, expected) in [
            (
                Placement::Start,
                ["Inserted", "Sales Chart", "Data", "Tail"],
            ),
            (Placement::End, ["Sales Chart", "Data", "Tail", "Inserted"]),
            (
                Placement::Position(Position::new(1)),
                ["Sales Chart", "Inserted", "Data", "Tail"],
            ),
            (
                Placement::before("/sheet[2]").expect("before placement"),
                ["Sales Chart", "Inserted", "Data", "Tail"],
            ),
            (
                Placement::after("/sheet[1]").expect("after placement"),
                ["Sales Chart", "Inserted", "Data", "Tail"],
            ),
            (
                Placement::inside_at("/", Position::new(1)).expect("inside placement"),
                ["Sales Chart", "Inserted", "Data", "Tail"],
            ),
        ] {
            let added = source
                .add(
                    "/",
                    NewNode::wire("sheet")
                        .prop(litchi_ops::Key::wire("name"), "Inserted")
                        .at(placement),
                )
                .expect("insert worksheet");
            assert_eq!(order(&added.file), expected);
            let path = added.path.to_string();
            assert_eq!(sheet_name(&added.file, &path), "Inserted");
        }
    }
}

#[test]
fn add_defaults_to_collision_free_name_and_preserves_active_tab_identity() {
    for eager in [false, true] {
        let source = open_owner(&fixture(), eager);
        let active = active_tab_name(&source.to_bytes().expect("publish source"));
        let claimed = source
            .add(
                "/",
                NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Sheet1"),
            )
            .expect("claim first default name");
        let added = claimed
            .file
            .add("/", NewNode::wire("sheet"))
            .expect("insert default worksheet");
        let path = added.path.to_string();
        assert_eq!(sheet_name(&added.file, &path), "Sheet2");
        assert_eq!(
            active_tab_name(&added.file.to_bytes().expect("publish insertion")),
            active,
            "active tab follows its stable identity"
        );
        let reopened = open_owner(&added.file.to_bytes().expect("publish insertion"), eager);
        assert_eq!(sheet_name(&reopened, &path), "Sheet2");
    }
}

#[test]
fn add_admits_visibility_properties_and_rejects_invalid_names_positions_and_parents() {
    let source = open_owner(&fixture(), false);
    let hidden = source
        .add(
            "/",
            NewNode::wire("sheet")
                .prop(litchi_ops::Key::wire("name"), "Hidden")
                .prop(litchi_ops::Key::wire("hidden"), true),
        )
        .expect("hidden worksheet");
    let hidden_path = hidden.path.to_string();
    assert_eq!(
        hidden
            .file
            .get(&hidden_path)
            .expect("hidden path")
            .view()
            .format()
            .expect("hidden properties")
            .find(|property| property.key() == "visibility")
            .map(|property| property.value().to_string()),
        Some("hidden".to_owned())
    );

    let very_hidden = source
        .add(
            "/",
            NewNode::wire("sheet")
                .prop(litchi_ops::Key::wire("name"), "Very Hidden")
                .prop(litchi_ops::Key::wire("visibility"), "veryHidden"),
        )
        .expect("very hidden worksheet");
    let very_hidden_path = very_hidden.path.to_string();
    assert_eq!(
        very_hidden
            .file
            .get(&very_hidden_path)
            .expect("very hidden path")
            .view()
            .format()
            .expect("very hidden properties")
            .find(|property| property.key() == "visibility")
            .map(|property| property.value().to_string()),
        Some("veryHidden".to_owned())
    );

    let duplicate = source
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "data"),
        )
        .expect_err("duplicate sheet name");
    assert_eq!(duplicate.code(), Code::DuplicateName);
    let invalid = source
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "bad/name"),
        )
        .expect_err("invalid sheet name");
    assert_eq!(invalid.code(), Code::InvalidValue);
    let out_of_range = source
        .add(
            "/",
            NewNode::wire("sheet")
                .prop(litchi_ops::Key::wire("name"), "Too Far")
                .at(Placement::Position(Position::new(4))),
        )
        .expect_err("position after catalog");
    assert_eq!(out_of_range.code(), Code::OutOfRange);
    let wrong_parent = source
        .add("/sheet[1]", NewNode::wire("sheet"))
        .expect_err("worksheet parent");
    assert_eq!(wrong_parent.code(), Code::UnsupportedType);
}

#[test]
fn add_is_atomic_in_batches_and_can_be_followed_by_cell_edits() {
    let source = open_owner(&fixture(), false);
    let before = source.to_bytes().expect("publish source");
    let mut first = BatchItem::new("add");
    first.parent = Some("/".into());
    first.kind = Some("sheet".into());
    first.props = Some(Props::new().with(litchi_ops::Key::wire("name"), "Added"));
    let mut bad = BatchItem::new("add");
    bad.parent = Some("/".into());
    bad.kind = Some("not-a-sheet".into());
    let error = source
        .batch([first, bad], BatchMode::Atomic)
        .expect_err("atomic add batch");
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.code(), Code::UnsupportedElement);
    assert_eq!(source.to_bytes().expect("source unchanged"), before);

    let commit = source
        .edit(|edit| {
            let path = edit.add(
                "/",
                NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Added"),
            )?;
            edit.set(
                &format!("{path}/A1"),
                props! { litchi_ops::Key::wire("value") => "after add" },
            )?;
            Ok(path)
        })
        .expect("add then edit cell");
    assert_eq!(
        commit
            .file()
            .get(&format!("{}/A1", commit.value()))
            .expect("cell after add")
            .view()
            .text()
            .expect("cell text")
            .as_deref(),
        Some("after add")
    );
    let reopened = open_owner(&commit.file().to_bytes().expect("publish result"), false);
    assert_eq!(
        reopened
            .get(&format!("{}/A1", commit.value()))
            .expect("reopened cell")
            .view()
            .text()
            .expect("reopened cell text")
            .as_deref(),
        Some("after add")
    );
}

#[test]
fn mixed_set_add_move_batches_commit_sequentially_and_roll_back_atomically() {
    for eager in [false, true] {
        let source = open_owner(&fixture(), eager);
        let committed = source
            .batch(mixed_batch(false), BatchMode::Atomic)
            .expect("mixed set/add/move batch");
        assert_eq!(
            order(committed.file()),
            ["Renamed", "Tail", "Added", "Sales Chart"]
        );

        let before = source.to_bytes().expect("publish source");
        let error = source
            .batch(mixed_batch(true), BatchMode::Atomic)
            .expect_err("failing mixed batch");
        assert_eq!(error.item(), Some(3));
        assert_eq!(error.code(), Code::DuplicateName);
        assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
    }
}

fn mixed_batch(failing: bool) -> Vec<BatchItem<'static>> {
    let mut set = BatchItem::new("set");
    set.path = Some("/sheet[2]".into());
    set.props = Some(Props::new().with(litchi_ops::Key::wire("name"), "Renamed"));

    let mut add = BatchItem::new("add");
    add.parent = Some("/".into());
    add.kind = Some("sheet".into());
    add.props = Some(Props::new().with(litchi_ops::Key::wire("name"), "Added"));

    let mut move_to_end = BatchItem::new("move");
    move_to_end.path = Some("/sheet[1]".into());
    move_to_end.index = Some(3);

    let mut items = vec![set, add, move_to_end];
    if failing {
        let mut duplicate = BatchItem::new("set");
        duplicate.path = Some("/sheet[1]".into());
        duplicate.props = Some(Props::new().with(litchi_ops::Key::wire("name"), "Added"));
        items.push(duplicate);
    }
    items
}

#[test]
fn add_honors_semantic_limits_before_materializing_native_editor() {
    let source = open_owner(&fixture(), false);
    let limits = SemanticLimits::builder()
        .max_staged_bytes(1)
        .expect("staged limit")
        .build()
        .expect("limits");
    let error = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| {
                edit.add(
                    "/",
                    NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Added"),
                )
            },
        )
        .expect_err("staged limit");
    assert_eq!(error.code(), Code::LimitExceeded);
}

#[test]
fn created_workbook_can_add_edit_save_and_reopen_the_new_sheet() {
    let created = create(FileFormat::Xlsb).expect("create XLSB workbook");
    let added = created
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Added"),
        )
        .expect("add worksheet to created workbook");
    let path = added.path.to_string();
    let edited = added
        .file
        .set(
            &format!("{path}/A1"),
            props! { litchi_ops::Key::wire("value") => "created-add" },
        )
        .expect("edit cell in added worksheet");
    let saved = edited.to_bytes().expect("save created workbook");
    let reopened = open_owner(&saved, true);
    assert_eq!(sheet_name(&reopened, &path), "Added");
    assert_eq!(
        reopened
            .get(&format!("{path}/A1"))
            .expect("reopened added cell")
            .view()
            .text()
            .expect("reopened added cell text")
            .as_deref(),
        Some("created-add")
    );
}

fn copy(source: i64) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/".into());
    item.kind = Some("sheet".into());
    item.index = Some(0);
    item.props = Some(
        Props::new()
            .with(litchi_ops::Key::wire("name"), "Budget")
            .with(litchi_ops::Key::wire("DuplicateFrom"), source),
    );
    item
}

#[test]
fn copy_uses_the_catalog_before_insertion_and_leaves_the_original_independent() {
    let blank = create(FileFormat::Xlsb)
        .unwrap()
        .set(
            "/Sheet1/A1",
            props! {litchi_ops::Key::wire("value")=>"Item"},
        )
        .unwrap();
    let excel = include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
    );
    for (source, index, original) in [
        (blank, 1, "/Sheet1/A1"),
        (open_owner(excel, false), 2, "/Sheet1/A1"),
    ] {
        let before = source.to_bytes().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = source.batch([copy(index)], mode).unwrap();
            let result = open_owner(&commit.file().to_bytes().unwrap(), true);
            assert_eq!(sheet_name(&result, "/sheet[1]"), "Budget");
            let text = |book: &File, path: &str| {
                book.get(path)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .unwrap()
                    .to_string()
            };
            assert_eq!(text(&result, "/Budget/A1"), "Item");
            let changed = result
                .set(
                    "/Budget/A1",
                    props! {litchi_ops::Key::wire("value")=>"Service"},
                )
                .unwrap();
            assert_eq!(text(&changed, original), "Item");
            assert_eq!(text(&changed, "/Budget/A1"), "Service");
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
            let dump = result.dump().unwrap();
            create(FileFormat::Xlsb)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
        }
    }
}

#[test]
fn a_copy_refuses_the_wrong_source_and_names_the_callers_key() {
    let book = open_owner(&fixture(), false);
    for (index, code) in [
        (1, Code::UnsupportedProperty),
        (0, Code::InvalidValue),
        (4, Code::InvalidValue),
    ] {
        let err = book.batch([copy(index)], BatchMode::Atomic).unwrap_err();
        assert_eq!(err.code(), code);
        assert_eq!(err.property_wire(), Some("DuplicateFrom"));
    }
}

#[test]
fn warning_skips_only_the_copy_when_a_pivot_report_owns_the_data() {
    let source = open_owner(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-visual-analytics.xlsb"),
        false,
    );
    check_copy_warning(&source);
}

#[test]
fn a_missing_query_connection_names_the_part_and_skips_only_the_copy() {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    use litchi_xlsb::raw::Records;
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-connections.xlsb");
    let mut package = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let path = "/xl/queryTables/queryTable1.bin";
    let query = package.get_part_mut(&PackURI::new(path).unwrap()).unwrap();
    let mut data = query.blob().to_vec();
    let mut records = Records::new(&data, Default::default());
    let begin = records
        .by_ref()
        .map(Result::unwrap)
        .find(|r| r.kind().get() == 0x01bf)
        .unwrap();
    let id = records.offset() - begin.len() + 6;
    data[id] = 99;
    query.set_blob(data);
    let bytes = PackageWriter::to_bytes(&package).unwrap();
    let book = open_owner(&bytes, false);
    let error = book.apply(copy(1)).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert!(error.message().contains(path), "{error}");
    assert_eq!(book.to_bytes().unwrap(), bytes);
    check_copy_warning(&book);
}

fn check_copy_warning(source: &File) {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{ItemResult, Key};
    let warn = Options::new().unsupported(Unsupported::Warn);
    let key = "DuPlicateFrom";
    for props in [
        Props::new()
            .with(Key::wire(key), 1)
            .with(Key::wire("name"), "Budget"),
        Props::new()
            .with(Key::wire("name"), "Budget")
            .with(Key::wire(key), 1),
    ] {
        let mut item = copy(1);
        item.props = Some(props);
        let one = source.apply_with(item.clone(), &warn).unwrap();
        assert_eq!(one.value().warnings[0].property_wire(), Some(key));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = source.batch_with([item.clone()], &warn.mode(mode)).unwrap();
            assert!(
                matches!(&batch.value()[0],ItemResult::Applied(a) if a.changed && a.warnings[0].property_wire()==Some(key))
            );
            assert_eq!(sheet_name(batch.file(), "/sheet[1]"), "Budget");
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                source.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn copying_an_unlocked_excel_sheet_retains_validations_and_notes() {
    use litchi_ops::Key;
    let source = open_owner(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-interaction-print.xlsb"),
        false,
    );
    let file = source
        .set("/", props! {Key::wire("workbook.lockStructure")=>false})
        .unwrap();
    let copied = file.apply(copy(1)).unwrap();
    let book = litchi_xlsb::Workbook::new(Cursor::new(copied.file().to_bytes().unwrap())).unwrap();
    let new = book.worksheet(0).unwrap();
    let old = book.worksheet(1).unwrap();
    assert_eq!(new.data_validations().len(), 7);
    assert_eq!(new.data_validations(), old.data_validations());
    assert!(!new.comments().is_empty());
    assert_eq!(new.comments(), old.comments());
}

#[test]
fn copies_keep_a_private_query_output_and_the_workbook_connection() {
    use litchi_opc::{OpcPackage, PackURI};
    use litchi_xlsb::raw::Records;
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-connections.xlsb");
    let book = open_owner(bytes, false);
    let connections = PackURI::new("/xl/connections.bin").unwrap();
    let original = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    for index in [1, 2] {
        let src = PackURI::new(format!("/xl/queryTables/queryTable{index}.bin")).unwrap();
        let prior = original.get_part(&src).unwrap().blob();
        let saved = book.apply(copy(index)).unwrap().file().to_bytes().unwrap();
        let opc = OpcPackage::from_bytes(&saved, Default::default()).unwrap();
        assert_eq!(
            opc.get_part(&connections).unwrap().blob(),
            original.get_part(&connections).unwrap().blob()
        );
        assert_eq!(opc.get_part(&src).unwrap().blob(), prior);
        let mut new_queries = opc.iter_parts().filter(|p| {
            p.content_type() == "application/vnd.ms-excel.queryTable"
                && original.part_metadata(p.partname()).is_none()
        });
        let output = new_queries.next().unwrap().partname().clone();
        assert!(new_queries.next().is_none());
        let added = opc.get_part(&output).unwrap().blob();
        let offset = Records::new(prior, Default::default())
            .map(Result::unwrap)
            .find(|r| r.kind().get() == 0x01bf)
            .unwrap()
            .offset();
        assert_ne!(&added[..offset], &prior[..offset]);
        assert_eq!(&added[offset..], &prior[offset..]);
        let after = open_owner(&saved, true);
        let removed = after.remove("/Budget").unwrap().to_bytes().unwrap();
        let left = OpcPackage::from_bytes(&removed, Default::default()).unwrap();
        assert!(left.part_metadata(&output).is_none());
        assert_eq!(left.get_part(&src).unwrap().blob(), prior);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = book.batch([copy(index)], mode).unwrap();
            assert_eq!(edit.file().to_bytes().unwrap(), saved);
            let undo = edit.patch().inverse().apply(edit.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), bytes);
            create(FileFormat::Xlsb)
                .unwrap()
                .batch(after.dump().unwrap().items(), mode)
                .unwrap();
        }
    }
}
