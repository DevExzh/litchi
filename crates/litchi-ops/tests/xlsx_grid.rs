//! Worksheet insertions, deletions and shifts through the command channel.
#![cfg(feature = "xlsx")]

#[path = "xlsx_grid/controls.rs"]
mod controls;
#[path = "xlsx_grid/encoding.rs"]
mod encoding;
#[path = "xlsx_grid/reorder.rs"]
mod reorder;

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Props, props};

fn new() -> File {
    litchi_ops::create(FileFormat::Xlsx).unwrap()
}

fn add(
    kind: &'static str,
    index: Option<i32>,
    props: impl litchi_ops::IntoProps<'static>,
) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/Sheet1".into());
    item.kind = Some(kind.into());
    item.index = index;
    item.props = Some(Props::from_props(props).unwrap());
    item
}

fn read(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn text(file: &File, path: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .map(|s| s.into_owned())
}

#[test]
fn insert_and_delete_update_cross_sheet_references_and_keep_literal_strings() {
    let initial = new()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file
        .set(
            "/Sheet1/B2",
            props! {Key::wire("value")=>"kept",Key::wire("font.bold")=>true},
        )
        .unwrap()
        .set("/Sheet1/C3", props! {Key::wire("formula")=>"SUM($B$1:B2)"})
        .unwrap()
        .set(
            "/Other/D4",
            props! {Key::wire("formula")=>r#"Sheet1!$B$2&"B2"&B2"#},
        )
        .unwrap();
    let before = initial.to_bytes().unwrap();
    let added=initial.batch([
        add("row",Some(1),props!{Key::wire("cols")=>3,Key::wire("height")=>"21pt",Key::wire("hidden")=>true}),
        add("column",None,props!{Key::wire("hidden")=>true,Key::wire("width")=>14,Key::wire("name")=>"B"}),
    ],BatchMode::Atomic).unwrap();
    let shifted = litchi_ops::open_bytes(added.file().to_bytes().unwrap()).unwrap();
    assert_eq!(
        read(&shifted, "/Sheet1/row[2]", "height").as_deref(),
        Some("21pt")
    );
    assert_eq!(
        read(&shifted, "/Sheet1/col[B]", "width").as_deref(),
        Some("14")
    );
    for path in ["/Sheet1/row[2]", "/Sheet1/col[B]"] {
        assert_eq!(read(&shifted, path, "hidden").as_deref(), Some("true"));
    }
    assert_eq!(text(&shifted, "/Sheet1/C3").as_deref(), Some("kept"));
    assert_eq!(
        read(&shifted, "/Sheet1/C3", "font.bold").as_deref(),
        Some("true")
    );
    assert_eq!(
        read(&shifted, "/Sheet1/D4", "formula").as_deref(),
        Some("SUM($C$1:C3)")
    );
    assert_eq!(
        read(&shifted, "/Other/D4", "formula").as_deref(),
        Some(r#"Sheet1!$C$3&"B2"&B2"#)
    );
    let deleted = shifted.remove("/Sheet1/2:3").unwrap();
    assert_eq!(
        read(&deleted, "/Other/D4", "formula").as_deref(),
        Some(r#"#REF!&"B2"&B2"#)
    );
    assert!(
        read(&deleted, "/Sheet1/D2", "formula")
            .unwrap()
            .contains("$C$1:C1")
    );
    assert!(
        deleted
            .remove("/Sheet1/B:C")
            .unwrap()
            .get("/Sheet1/B2")
            .is_ok()
    );
    assert_eq!(
        added
            .patch()
            .inverse()
            .apply(added.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
}

#[test]
fn shift_moves_the_affected_band_only() {
    let source = new()
        .set("/Sheet1/A1:B2", props! {Key::wire("value")=>1})
        .unwrap()
        .set("/Sheet1/B4", props! {Key::wire("value")=>4})
        .unwrap()
        .set("/Sheet1/D2", props! {Key::wire("value")=>9})
        .unwrap();
    for (direction, dest, from, value) in [("left", "C2", "D2", "9"), ("up", "B3", "B4", "4")] {
        let mut item = BatchItem::new("remove");
        item.path = Some("/Sheet1/B2".into());
        item.props = Some(Props::new().with(Key::wire("shift"), direction));
        let commit = source.apply(item).unwrap();
        let file = commit.file();
        assert_eq!(text(file, "/Sheet1/B2").as_deref(), Some("(empty)"));
        assert_eq!(text(file, "/Sheet1/A2").as_deref(), Some("1"));
        assert_eq!(
            text(file, &format!("/Sheet1/{dest}")).as_deref(),
            Some(value)
        );
        assert_eq!(
            text(file, &format!("/Sheet1/{from}")).as_deref(),
            Some("(empty)")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(file)
                .unwrap()
                .to_bytes()
                .unwrap(),
            source.to_bytes().unwrap()
        );
    }
}

#[test]
fn consecutive_row_adds_share_one_edit_and_return_each_path() {
    for index in [None, Some(0)] {
        let items = (0..1000).map(|i| {
            add(
                "row",
                index,
                props! {Key::wire("height")=>if i==0 {24} else {18}},
            )
        });
        let commit = new().batch(items, BatchMode::Atomic).unwrap();
        assert_eq!(commit.diagnostics().commits(), 1);
        assert_eq!(commit.value().len(), 1000);
        let path = if index.is_some() {
            "/Sheet1/row[1000]"
        } else {
            "/Sheet1/row[1]"
        };
        assert_eq!(read(commit.file(), path, "height").as_deref(), Some("24pt"));
    }
}

#[test]
fn invalid_and_unsupported_row_properties_remain_distinct() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    for props in [
        props! {Key::wire("UnknownKey")=>1,Key::wire("hidden")=>true},
        props! {Key::wire("hidden")=>true,Key::wire("UnknownKey")=>1},
    ] {
        let row = add("row", None, props);
        let commit = new().apply_with(row.clone(), &warn).unwrap();
        assert_eq!(
            commit.value().warnings[0].property_wire(),
            Some("UnknownKey")
        );
        assert_eq!(
            read(commit.file(), "/Sheet1/row[1]", "hidden").as_deref(),
            Some("true")
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = new()
                .batch_with([row.clone(), row.clone()], &warn.mode(mode))
                .unwrap();
            assert!(commit.value().iter().all(|x|matches!(x,ItemResult::Applied(a) if a.changed && a.warnings[0].property_wire()==Some("UnknownKey"))));
        }
    }
    let invalid = add(
        "row",
        None,
        props! {Key::wire("cols")=>16385,Key::wire("hidden")=>true},
    );
    assert_eq!(
        new().apply_with(invalid, &warn).unwrap_err().code(),
        Code::InvalidValue
    );
    assert!(
        new()
            .apply(add("col", Some(0), props! {Key::wire("name")=>"C"}))
            .is_err()
    );
}

// Deleting a merge anchor removes its value and contracts the merge.
#[test]
fn cells_formulas_and_merges_follow_the_same_displacement() {
    let source = new()
        .set("/Sheet1/A1:C3", props! {Key::wire("value")=>12})
        .unwrap()
        .set("/Sheet1/D4", props! {Key::wire("formula")=>"SUM($A$1:C3)"})
        .unwrap()
        .set("/Sheet1/B7:C9", props! {Key::wire("merge")=>true})
        .unwrap();
    for (kind, path, formula, anchor, merged) in [
        ("row", "D5", "SUM($A$1:C4)", "B8", Some("B8:C10")),
        ("column", "E4", "SUM($A$1:D3)", "C7", Some("C7:D9")),
        ("row[2]", "D3", "SUM($A$1:C2)", "B6", Some("B6:C8")),
        ("col[B]", "C4", "SUM($A$1:B3)", "B7", Some("B7:B9")),
    ] {
        let file = if kind.contains('[') {
            source.remove(format!("/Sheet1/{kind}").as_str()).unwrap()
        } else {
            source
                .apply(add(kind, Some(1), Props::new()))
                .unwrap()
                .file()
                .clone()
        };
        let file = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
        assert_eq!(
            read(&file, &format!("/Sheet1/{path}"), "formula").as_deref(),
            Some(formula)
        );
        assert_eq!(
            read(&file, &format!("/Sheet1/{anchor}"), "merge").as_deref(),
            merged
        );
    }
}

fn remove(path: impl Into<String>) -> BatchItem<'static> {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into().into());
    item
}

#[test]
fn grouped_deletions_use_current_positions_and_undo_exactly() {
    let seed = new()
        .set("/Sheet1/A1:G7", props! {Key::wire("value")=>1})
        .unwrap()
        .set(
            "/Sheet1/D4",
            props! {Key::wire("value")=>99,Key::wire("font.bold")=>true},
        )
        .unwrap()
        .set("/Sheet1/G7", props! {Key::wire("formula")=>"SUM(A1:F6)+D4"})
        .unwrap()
        .set("/Sheet1/B8:E10", props! {Key::wire("merge")=>true})
        .unwrap();
    let before = seed.to_bytes().unwrap();
    for paths in [
        ["/Sheet1/row[5]", "/Sheet1/row[2]", "/Sheet1/row[2]"],
        ["/Sheet1/col[E]", "/Sheet1/col[B]", "/Sheet1/col[B]"],
        ["/Sheet1/A2", "/Sheet1/B2", "/Sheet1/A2"],
    ] {
        let sequential = paths
            .iter()
            .fold(seed.clone(), |book, p| book.remove(*p).unwrap());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let grouped = seed.batch(paths.map(remove), mode).unwrap();
            assert_eq!(grouped.diagnostics().commits(), 1);
            assert_eq!(
                grouped.file().to_bytes().unwrap(),
                sequential.to_bytes().unwrap()
            );
            assert_eq!(
                grouped
                    .patch()
                    .inverse()
                    .apply(grouped.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
            assert!(
                matches!(&grouped.value()[2],ItemResult::Applied(a) if a.changed==(paths[2]!=paths[0]))
            );
        }
    }
    for p in ["/Sheet1/row[8]", "/Sheet1/col[B]"] {
        let one = seed.apply(remove(p)).unwrap();
        assert_eq!(
            one.patch()
                .inverse()
                .apply(one.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        assert!(read(one.file(), "/Sheet1/B8", "merge").is_some());
    }
}

#[test]
fn failures_inside_a_deletion_run_keep_their_item() {
    let seed = new()
        .set("/Sheet1/A1:E5", props! {Key::wire("value")=>1})
        .unwrap();
    for paths in [
        [
            "/Sheet1/row[1]",
            "/Sheet1/row[1]",
            "/Sheet1/row[8]",
            "/Sheet1/row[1]",
        ],
        [
            "/Sheet1/col[A]",
            "/Sheet1/col[A]",
            "/Sheet1/col[H]",
            "/Sheet1/col[A]",
        ],
        ["/Sheet1/A1", "/Sheet1/B1", "/Sheet1/XFE2", "/Sheet1/C1"],
    ] {
        let items = paths.map(remove);
        let err = seed.batch(items.clone(), BatchMode::Atomic).unwrap_err();
        assert_eq!(err.item(), Some(2));
        let best = seed.batch(items, BatchMode::BestEffort).unwrap();
        assert!(matches!(&best.value()[2],ItemResult::Failed(e) if e.item()==Some(2)));
        assert!(matches!(&best.value()[3],ItemResult::Applied(a) if a.changed));
    }
}

#[test]
fn recent_excel_metadata_allows_insertion() {
    for f in [
        "cell-multi-line.xlsx",
        "hyperlink_formula.xlsx",
        "named-ranges-hidden.xlsx",
    ] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ooxml/xlsx")
            .join(f);
        let file = litchi_ops::open(path).unwrap();
        let mut insert = add("row", Some(0), Props::new());
        insert.parent = Some("/sheet[1]".into());
        file.apply(insert).unwrap_or_else(|e| panic!("{f}: {e}"));
    }
}

#[test]
fn dense_tail_deletions_share_a_commit_even_when_the_axis_shrinks() {
    let seed = new()
        .set("/Sheet1/A1:G7", props! {Key::wire("value")=>1})
        .unwrap();
    for paths in [
        ["row[7]", "row[6]", "row[5]"],
        ["col[G]", "col[F]", "col[E]"],
    ] {
        let batch = seed
            .batch(
                paths.map(|p| remove(format!("/Sheet1/{p}"))),
                BatchMode::Atomic,
            )
            .unwrap();
        assert_eq!(batch.diagnostics().commits(), 1);
    }
}

#[test]
fn physical_width_and_hidden_are_applied_together() {
    for props in [
        props! {Key::wire("WiDtH")=>"2cm",Key::wire("hidden")=>true},
        props! {Key::wire("hidden")=>true,Key::wire("WiDtH")=>"2cm"},
    ] {
        let warn = Options::new().unsupported(Unsupported::Warn);
        let item = add("column", Some(1), props);
        let commit = new().apply_with(item.clone(), &warn).unwrap();
        assert!(commit.value().warnings.is_empty());
        assert_eq!(
            read(commit.file(), "/Sheet1/col[B]", "width").as_deref(),
            Some("10.85546875")
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = new().batch_with([item.clone()], &warn.mode(mode)).unwrap();
            assert!(
                matches!(&batch.value()[0],ItemResult::Applied(a) if a.changed && a.warnings.is_empty())
            );
            assert_eq!(
                read(batch.file(), "/Sheet1/col[B]", "hidden").as_deref(),
                Some("true")
            );
        }
    }
}

fn shift(path: &str, direction: &'static str) -> BatchItem<'static> {
    let mut item = remove(path);
    item.props = Some(Props::new().with(Key::wire("Shift"), direction));
    item
}

#[test]
fn consecutive_cell_shifts_match_individual_commands_and_undo() {
    let seed = new()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file
        .set("/Sheet1/A1:F7", props! {Key::wire("value")=>1})
        .unwrap()
        .set(
            "/Sheet1/C1",
            props! {Key::wire("formula")=>"SUM(A2:C2,A3:C3,A4:C4)"},
        )
        .unwrap()
        .set("/Sheet1/A6", props! {Key::wire("formula")=>"A7+$A$2+B2"})
        .unwrap()
        .set(
            "/Other/A1",
            props! {Key::wire("formula")=>"Sheet1!A2+Sheet1!A7+A7"},
        )
        .unwrap();
    let before = seed.to_bytes().unwrap();
    for (dir, addresses) in [("up", ["A4", "A2", "A2"]), ("left", ["C2", "A2", "A2"])] {
        let items = addresses.map(|a| shift(&format!("/Sheet1/{a}"), dir));
        let seq = items.iter().fold(seed.clone(), |f, item| {
            f.apply(item).unwrap().file().clone()
        });
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let run = seed.batch(items.clone(), mode).unwrap();
            assert_eq!(run.diagnostics().commits(), 1);
            let file = run.file();
            if dir == "up" {
                assert_eq!(
                    read(file, "/Sheet1/A3", "formula").as_deref(),
                    Some("A4+#REF!+B2")
                );
                assert_eq!(
                    read(file, "/Other/A1", "formula").as_deref(),
                    Some("Sheet1!#REF!+Sheet1!A4+A7")
                );
            }
            assert_eq!(file.to_bytes().unwrap(), seq.to_bytes().unwrap());
            assert_eq!(
                run.patch()
                    .inverse()
                    .apply(file)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
        }
    }
}

#[test]
fn a_refused_shift_warns_without_falling_back_to_erasing_the_cell() {
    let seed = new()
        .set("/Sheet1/A2", props! {Key::wire("value")=>1})
        .unwrap()
        .set("/Sheet1/A4:B4", props! {Key::wire("merge")=>true})
        .unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    let item = shift("/Sheet1/A2", "up");
    let before = seed.to_bytes().unwrap();
    let result = seed.apply_with(item.clone(), &warn).unwrap();
    assert_eq!(result.value().warnings[0].property_wire(), Some("Shift"));
    assert!(!result.value().changed);
    assert_eq!(before, result.file().to_bytes().unwrap());
    assert_eq!(
        seed.apply_with(shift("/Sheet1/A2", "sideways"), &warn)
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut set = BatchItem::new("set");
        set.path = Some("/Sheet1/C5".into());
        set.props = Some(Props::new().with(Key::wire("value"), 7));
        let run = seed
            .batch_with([set, item.clone()], &warn.mode(mode))
            .unwrap();
        assert!(
            matches!(&run.value()[1],ItemResult::Applied(a) if !a.changed && a.warnings[0].property_wire()==Some("Shift"))
        );
        assert_eq!(text(run.file(), "/Sheet1/C5").as_deref(), Some("7"));
        assert_eq!(text(run.file(), "/Sheet1/A2").as_deref(), Some("1"));
    }
}

#[test]
fn full_width_shift_is_a_row_deletion() {
    let seed = new()
        .set("/Sheet1/B2", props! {Key::wire("value")=>5})
        .unwrap()
        .set("/Sheet1/D4", props! {Key::wire("formula")=>"B2+C4"})
        .unwrap();
    let cut = seed.apply(shift("/Sheet1/A2:XFD2", "up")).unwrap();
    assert_eq!(
        cut.file().to_bytes().unwrap(),
        seed.remove("/Sheet1/row[2]").unwrap().to_bytes().unwrap()
    );
}

#[test]
fn upward_shift_preserves_rows_visited_on_the_way() {
    let book = new()
        .set("/Sheet1/A6", props! {Key::wire("value")=>5})
        .unwrap();
    let item = shift("/Sheet1/A2", "up");
    let once = book.apply(&item).unwrap();
    let twice = once.file().apply(&item).unwrap();
    let batch = book.batch([item.clone(), item], BatchMode::Atomic).unwrap();
    assert_eq!(batch.diagnostics().commits(), 1);
    assert_eq!(
        batch.file().to_bytes().unwrap(),
        twice.file().to_bytes().unwrap()
    );
}

#[test]
fn shift_warns_about_the_unknown_key_in_either_order() {
    let file = new()
        .set("/Sheet1/B3", props! {Key::wire("value")=>9})
        .unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for props in [
        Props::new()
            .with(Key::wire("ExtraKey"), 1)
            .with(Key::wire("Shift"), "up"),
        Props::new()
            .with(Key::wire("Shift"), "up")
            .with(Key::wire("ExtraKey"), 1),
    ] {
        let mut item = remove("/Sheet1/B2");
        item.props = Some(props);
        let error = file.apply(item.clone()).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("ExtraKey"));
        let single = file.apply_with(item.clone(), &warn).unwrap();
        assert_eq!(single.value().warnings[0].property_wire(), Some("ExtraKey"));
        assert_eq!(text(single.file(), "/Sheet1/B2").as_deref(), Some("9"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch_with([item.clone()], &warn.mode(mode)).unwrap();
            assert!(
                matches!(&batch.value()[0],ItemResult::Applied(a) if a.changed && a.warnings[0].property_wire()==Some("ExtraKey"))
            );
            assert_eq!(text(batch.file(), "/Sheet1/B2").as_deref(), Some("9"));
        }
    }
    let mut conflict = remove("/Sheet1/B2");
    conflict.props = Some(
        Props::new()
            .with(Key::wire("Shift"), "up")
            .with(Key::wire("shift"), "left"),
    );
    assert!(file.apply_with(conflict, &warn).is_err());
}

#[test]
fn three_dimensional_sums_only_block_shifts_within_the_span() {
    let file = new()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Third"))
        .unwrap()
        .file
        .set("/Sheet1/B6", props! {Key::wire("value")=>3})
        .unwrap()
        .set("/Other/B6", props! {Key::wire("value")=>2})
        .unwrap()
        .set(
            "/Other/A1",
            props! {Key::wire("formula")=>"SUM(Other:Third!B6)"},
        )
        .unwrap();
    let shifted = file.apply(shift("/Sheet1/B3", "up")).unwrap();
    assert_eq!(text(shifted.file(), "/Sheet1/B5").as_deref(), Some("3"));
    assert_eq!(
        read(shifted.file(), "/Other/A1", "formula"),
        read(&file, "/Other/A1", "formula")
    );
    assert!(file.apply(shift("/Other/B3", "up")).is_err());
}

fn distant_shift(path: &str, sheet: usize) {
    let book = litchi_ops::open_bytes(
        std::fs::read(
            std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data")
                .join(path),
        )
        .unwrap(),
    )
    .unwrap();
    let root = format!("/sheet[{sheet}]");
    let book = book
        .set(&format!("{root}/ZZ901"), props! {Key::wire("value")=>5})
        .unwrap();
    for (at, dir) in [("ZZ900", "up"), ("ZY901", "left")] {
        let path = format!("{root}/{at}");
        let moved = book
            .apply(shift(&path, dir))
            .unwrap_or_else(|err| panic!("{path} failed with {}", err.message()));
        assert_eq!(text(moved.file(), &path).as_deref(), Some("5"));
    }
}

#[test]
fn pivots_only_block_shifts_through_their_source_or_location() {
    distant_shift("ooxml/xlsx/Pivot1_Row.xlsx", 1);
    distant_shift("ooxml/xlsx/Pivot1_Row.xlsx", 2);
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/ooxml/xlsx/Pivot1_Row.xlsx").to_vec(),
    )
    .unwrap();
    for path in ["/Sheet1/A3", "/Sheet2/A3"] {
        let error = file.apply(shift(path, "up")).unwrap_err();
        assert!(error.message().contains("pivot"), "{error}");
    }
}

#[test]
fn unrelated_formula_syntax_and_rule_styles_are_inert() {
    for (path, sheet) in [
        (
            "libreoffice-core/sc/qa/unit/data/xlsx/LambdaAndRelatedFunctions.xlsx",
            1,
        ),
        ("libreoffice-core/sc/qa/unit/data/xlsx/tdf134455.xlsx", 1),
        ("ooxml/xlsx/condFormat_cellis.xlsx", 2),
        ("microsoft-office/excel/excel-metadata.xlsx", 2),
    ] {
        distant_shift(path, sheet);
    }
}

#[test]
fn unrelated_chart_shapes_and_controls_allow_both_shifts() {
    distant_shift(
        "libreoffice-core/chart2/qa/extras/data/xlsx/boxWhisker.xlsx",
        1,
    );
    distant_shift("microsoft-office/excel/excel-form-controls.xlsx", 1);
    distant_shift("ooxml/defined-names/chart-usershape.xlsx", 2);
    distant_shift("ooxml/defined-names/vml-br.xlsx", 2);
}
