//! Read and edit the same auto-filter node in packaged and flat sheets.

use super::{Must, NewNode, json, props, styled_inputs};
use litchi_ops::{Key, open_bytes};

#[test]
fn filter_ranges_round_trip_without_rewriting_equal_ranges() {
    for input in styled_inputs(
        "",
        "<table:table-column/><table:table-row><table:table-cell/></table:table-row>",
    ) {
        let file = open_bytes(input).must();
        let file = file
            .add(
                "/S",
                NewNode::wire("autofilter").prop(Key::wire("range"), "A1:B5"),
            )
            .must()
            .file;
        let bytes = file.to_bytes().must();
        let file = open_bytes(bytes.clone()).must();
        let path = "/S/autofilter";
        assert_eq!(json(&file, path)["format"]["range"], "A1:B5");
        assert_eq!(
            file.set(path, props! {Key::wire("range")=>"A1:B5"})
                .must()
                .to_bytes()
                .must(),
            bytes
        );
        let edited = file.set(path, props! {Key::wire("range")=>"C1:D4"}).must();
        assert_eq!(json(&edited, path)["format"]["range"], "C1:D4");
        let cleared = edited.remove(path).must();
        assert_eq!(cleared.query("autofilter").must().count(), 0);
    }
}

#[test]
fn reversed_filter_endpoints_are_invalid() {
    let file = litchi_ops::create(litchi_core::FileFormat::Ods).must();
    let node = |r: &'static str| NewNode::wire("autofilter").prop(Key::wire("range"), r);
    let held = file.add("/Sheet1", node("A1:B5")).must().file;
    for range in ["B5:A1", "B1:A5", "A5:B1"] {
        assert!(file.add("/Sheet1", node(range)).is_err());
        assert!(
            held.set("/Sheet1/autofilter", props! {Key::wire("range")=>range})
                .is_err()
        );
    }
    assert_eq!(
        json(&held, "/Sheet1/autofilter")["format"]["range"],
        "A1:B5"
    );
}

#[test]
fn structural_changes_keep_the_filter_with_its_cells() {
    use litchi_ops::Placement;
    for input in styled_inputs(
        "",
        r#"<table:table-column table:number-columns-repeated="4"/><table:table-row table:number-rows-repeated="5"><table:table-cell table:number-columns-repeated="3"/><table:table-cell office:value-type="string"><text:p>X</text:p></table:table-cell></table:table-row>"#,
    ) {
        let file = open_bytes(input)
            .must()
            .set("/S", props! {Key::wire("autoFilter")=>"B2:D5"})
            .must();
        let range = |f: &litchi_ops::File| json(f, "/S/autofilter")["format"]["range"].clone();
        let insert = |kind| NewNode::wire(kind).at(Placement::Start);
        let shifted = file.add("/S", insert("row")).must().file;
        assert_eq!(range(&shifted), "B3:D6");
        assert_eq!(range(&shifted.remove("/S/row[4]").must()), "B3:D5");
        assert_eq!(range(&shifted.remove("/S/row[3]").must()), "B3:D5");
        let shifted = file.add("/S", insert("col")).must().file;
        assert_eq!(range(&shifted), "C2:E5");
        assert_eq!(json(&shifted, "/S/E1")["format"]["value"], "X");
        let shrunk = shifted.remove("/S/col[D]").must();
        assert_eq!(range(&shrunk), "C2:D5");
        assert_eq!(json(&shrunk, "/S/D5")["format"]["value"], "X");
    }
}

#[test]
fn sparse_filter_accepts_edits_before_materializing_its_rows() {
    for input in styled_inputs(
        "",
        "<table:table-column/><table:table-row><table:table-cell/></table:table-row>",
    ) {
        let file = open_bytes(input)
            .must()
            .set("/S", props! {Key::wire("autoFilter")=>"A1:C500"})
            .must();
        let shrunk = file.remove("/S/row[300]").must();
        assert_eq!(json(&shrunk, "/S/autofilter")["format"]["range"], "A1:C499");
        let grown = shrunk
            .add(
                "/S",
                NewNode::wire("row").at(litchi_ops::Placement::Position(
                    litchi_core::Position::new(100),
                )),
            )
            .must()
            .file;
        assert_eq!(json(&grown, "/S/autofilter")["format"]["range"], "A1:C500");
    }
}

#[test]
fn repeated_formula_rows_split_around_single_and_grouped_edits() {
    use super::{BatchItem, BatchMode, Placement, content_xml};
    use litchi_core::Position;
    let rows = r#"<table:table-column table:number-columns-repeated="4"/><table:table-row/><table:table-row table:number-rows-repeated="4"><table:table-cell table:number-columns-repeated="2" table:formula="of:=[.$A$9]+[.$C$1]" office:value-type="float" office:value="0"/></table:table-row><table:table-row table:number-rows-repeated="4"/>"#;
    for bytes in styled_inputs("", rows) {
        let file = open_bytes(bytes)
            .must()
            .set("/S", props! {Key::wire("autoFilter")=>"A1:D9"})
            .must();
        let check = |f: &litchi_ops::File, inserted: &[usize], last: usize, target: usize| {
            let out = content_xml(f);
            assert!(!out.contains("[.$A$9]"), "{out}");
            for row in 2..=last {
                for col in ["A", "B"] {
                    let p = format!("/S/{col}{row}");
                    let got = json(f, &p);
                    let expected = format!("of:=[.$A${target}]+[.$C$1]");
                    if inserted.contains(&row) {
                        assert!(got["format"]["formula"].is_null(), "{got}");
                    } else {
                        assert_eq!(got["format"]["formula"], expected, "{p}");
                    }
                }
            }
        };
        for n in [2, 3, 5] {
            let added = file
                .add(
                    "/S",
                    NewNode::wire("row").at(Placement::Position(Position::new(n - 1))),
                )
                .must();
            check(&added.file, &[n], 6, 10);
            let removed = file.remove(format!("/S/row[{n}]").as_str()).must();
            check(&removed, &[], 4, 8);
        }
        let items = [1, 3, 6].map(|index| {
            let mut item = BatchItem::new("add");
            item.parent = Some("/S".into());
            item.kind = Some("row".into());
            item.index = Some(index);
            item
        });
        let commit = file.batch(items, BatchMode::Atomic).must();
        check(commit.file(), &[2, 4, 7], 8, 12);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
    }
}
