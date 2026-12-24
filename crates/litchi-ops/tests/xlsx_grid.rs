//! Worksheet insertions, deletions and shifts through the command channel.
#![cfg(feature = "xlsx")]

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

// Calc's insertByIndex/removeByIndex on the same rows and columns.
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
        ("col[B]", "C4", "SUM($A$1:B3)", "B7", None),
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
