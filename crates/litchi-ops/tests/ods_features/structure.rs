//! Spreadsheet references carried by structures outside the edited line.
use std::io::Write as _;

use super::{File, Must, NewNode, part, props};
use litchi_ops::{Key, Placement};

pub(super) fn input(styles: &str, before: &str, rows: &str, after: &str, extra: &str) -> File {
    let xml = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3"><office:automatic-styles>{styles}</office:automatic-styles><office:body><office:spreadsheet>{before}<table:table table:name="S"><table:table-column table:number-columns-repeated="4"/>{rows}{after}</table:table><table:table table:name="Other"><table:table-row/></table:table>{extra}</office:spreadsheet></office:body></office:document-content>"#
    );
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer.add_file("content.xml", xml.as_bytes()).unwrap();
    writer.add_file("styles.xml",br#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" office:version="1.3"><office:styles><style:style style:name="Good" style:family="table-cell"/></office:styles></office:document-styles>"#).unwrap();
    litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must()
}

/// A package with this `content.xml`, in whatever layout it has.
pub(super) fn packed(xml: &str) -> litchi_ops::Result<File> {
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let manifest = r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#;
    for (name, text) in [
        ("mimetype", "application/vnd.oasis.opendocument.spreadsheet"),
        ("content.xml", xml),
        ("META-INF/manifest.xml", manifest),
    ] {
        let stored = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        writer.start_file(name, stored).unwrap();
        writer.write_all(text.as_bytes()).unwrap();
    }
    litchi_ops::open_bytes(writer.finish().unwrap().into_inner())
}

const FILTER: &str = r#"<table:database-ranges><table:database-range table:name="Sales" table:display-filter-buttons="true" table:target-range-address="S.A1:S.D6"/></table:database-ranges>"#;
const ROWS: &str =
    r#"<table:table-row table:number-rows-repeated="6"><table:table-cell/></table:table-row>"#;
fn pos(i: usize) -> Placement<'static> {
    Placement::Position(litchi_core::Position::new(i))
}
fn xml(file: &File) -> String {
    part(file, "content.xml")
}

#[test]
fn functions_and_relative_names_keep_their_meaning() {
    let names = r#"<table:named-expressions><table:named-range table:name="nn" table:base-cell-address="$S.$D$2" table:cell-range-address="$S.B4:.$D$6"/><table:named-expression table:name="plus" table:base-cell-address="$S.$D$2" table:expression="of:=[.B4]+[.$B$5]"/></table:named-expressions>"#;
    let rows = format!(
        r#"{ROWS}<table:table-row><table:table-cell table:formula="of:=LOG10 ([.A4])+LOG10&#10;(A4)"/></table:table-row>"#
    );
    let f = input("", "", &rows, "", &format!("{names}{FILTER}"));
    let out = xml(&f.add("/S", NewNode::wire("row").at(pos(2))).must().file);
    assert!(out.contains("LOG10 ([.A5])"), "{out}");
    assert!(!out.contains("LOG11"));
    assert!(out.contains("$S.B4:.$D$7"));
    assert!(out.contains("[.B4]+[.$B$6]"));
    let moved = xml(&f.move_to("/S/row[3]", pos(5)).must());
    assert!(moved.contains("$S.B4:.$D$5"));
    let renamed = xml(&f.set("/S", props! {Key::wire("name")=>"New"}).must());
    assert!(renamed.contains("$New.$D$2"));
    let plain = input("", "", &rows, "", names);
    assert!(xml(&plain.set("/S", props! {Key::wire("name")=>"New"}).must()).contains("$New.$D$2"));
}

#[test]
fn rule_bases_and_maps_move_with_their_relative_references() {
    let styles = r#"<style:style style:name="c" style:family="table-cell"><style:map style:condition="is-true-formula([.B2]&gt;[$S.$C$5])" style:apply-style-name="Good" style:base-cell-address="S.B2"/></style:style>"#;
    let before = r#"<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content()&gt;[S.$C1]" table:base-cell-address="S.B2"/></table:content-validations>"#;
    let rules = r#"<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="S.B2:S.B6"><calcext:condition calcext:apply-style-name="Good" calcext:value="formula-is([.C2]=[.B1]+[.B4])" calcext:base-cell-address="S.B2"/></calcext:conditional-format></calcext:conditional-formats>"#;
    let f = input(styles, before, ROWS, rules, FILTER);
    for change in [
        f.move_to("/S/row[2]", pos(3)),
        f.move_to("/S/row[4]", pos(1)),
        f.remove("/S/row[2]"),
    ] {
        let out = xml(&change.must());
        assert!(out.contains("[.C2]=[.B1]+[.B4]"), "{out}");
        assert!(out.contains("[S.$C1]"));
        // A move between identical repeated rows may leave the original
        // extension alone. A changed sheet also gets a matching cell map.
        let extra = out.matches("of:is-true-formula([.C2]=").count();
        assert_eq!(
            out.matches("base-cell-address=\"S.B2\"").count(),
            3 + extra,
            "{out}"
        );
    }
    let out = xml(&f.add("/S", NewNode::wire("row").at(pos(2))).must().file);
    assert!(out.contains("[$S.$C$6]"));
    let f = input(styles, "", ROWS, "", "");
    let out = xml(&f.set("/S", props! {Key::wire("name")=>"New"}).must());
    assert!(out.contains("[$New.$C$5]"));
    assert!(out.contains("style:base-cell-address=\"New.B2\""));
}

#[test]
fn filter_criteria_and_destinations_follow_the_referenced_sheet() {
    let side = r#"<table:filter table:target-range-address="S.A10:S.C15" table:condition-source-range-address="S.E1:S.E3"/><table:sort table:target-range-address="S.H1"/>"#;
    for name in ["S", "Other"] {
        let extra = format!(
            r#"<table:database-ranges><table:database-range table:name="db" table:target-range-address="{name}.A1:{name}.C6">{side}</table:database-range></table:database-ranges>"#
        );
        let f = input("", "", ROWS, "", &extra);
        let out = xml(&f.add("/S", NewNode::wire("row").at(pos(0))).must().file);
        for addr in ["S.A11:S.C16", "S.E2:S.E4", "S.H2"] {
            assert!(out.contains(addr), "{out}");
        }
        let out = xml(&f.set("/S", props! {Key::wire("name")=>"New"}).must());
        assert!(out.contains(&side.replace("S.", "New.")));
        if name == "S" {
            let mut copy = litchi_ops::BatchItem::new("add");
            copy.parent = Some("/".into());
            copy.from = Some("/S".into());
            let out = xml(f.apply(copy).must().file());
            assert!(out.contains(side));
            assert!(out.contains(&side.replace("S.", "Sheet3.")));
        } else {
            assert!(f.remove("/S").is_err());
        }
    }
}

#[test]
fn calculated_lines_include_their_formula_edits_in_the_move() {
    let rows=(1..=6).map(|r|format!(r#"<table:table-row><table:table-cell office:value-type="float" office:value="{r}"/><table:table-cell table:formula="of:=[.A{r}]+[.B{r}]"/></table:table-row>"#)).collect::<String>();
    let f = input("", "", &rows, "", FILTER);
    for (from, to) in [(2, 4), (4, 2)] {
        let out = xml(&f
            .move_to(format!("/S/row[{from}]").as_str(), pos(to - 1))
            .must());
        for i in 1..=6 {
            assert!(out.contains(&format!("of:=[.A{i}]+[.B{i}]")), "{out}");
        }
    }
    let out = xml(&f.move_to("/S/col[B]", pos(0)).must());
    assert!(out.contains("of:=[.B2]+[.A2]"), "{out}");
    assert!(!xml(&f.remove("/S/row[4]").must()).contains("[.A6]"));
    assert!(!xml(&f.remove("/S/col[B]").must()).contains("table:formula"));
    let out = xml(&f.remove("/S/col[A]").must());
    for i in 1..=6 {
        assert!(out.contains(&format!("of:=[.#REF!]+[.A{i}]")), "{out}");
    }
}

#[test]
fn insert_runs_keep_paths_undo_and_error_positions() {
    use litchi_ops::{BatchItem, BatchMode, ItemResult};
    let rows=(1..=6).map(|r|format!(r#"<table:table-row><table:table-cell office:value-type="float" office:value="{r}"/><table:table-cell table:formula="of:=[.A{r}]"/></table:table-row>"#)).collect::<String>();
    let file = input("", "", &rows, "", FILTER);
    let add = |i: i32| {
        let mut x = BatchItem::new("add");
        x.parent = Some("/S".into());
        x.kind = Some("row".into());
        x.index = Some(i);
        x
    };
    let group = file.batch([1, 1, 3, 6].map(add), BatchMode::Atomic).must();
    for (item, i) in group.value().iter().zip([2, 2, 4, 7]) {
        let ItemResult::Applied(a) = item else {
            panic!("row not inserted")
        };
        assert!(a.changed);
        assert_eq!(
            a.path.as_ref().unwrap().to_string(),
            format!("/sheet[1]/row[{i}]")
        );
    }
    let changed = xml(group.file());
    assert!(changed.contains("S.A1:S.D10"));
    assert!(changed.contains("of:=[.A10]"));
    assert_eq!(
        group
            .patch()
            .inverse()
            .apply(group.file())
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
    let items = [1, 2, 10000, 3].map(add);
    assert_eq!(
        file.batch(items.clone(), BatchMode::Atomic)
            .unwrap_err()
            .item(),
        Some(2)
    );
    let best = file.batch(items, BatchMode::BestEffort).must();
    assert!(matches!(&best.value()[2], ItemResult::Failed(_)));
    assert!(xml(best.file()).contains("S.A1:S.D9"));
}

#[test]
fn merged_cells_follow_row_and_column_edits() {
    use litchi_ops::{BatchItem, BatchMode};
    for file in [super::workbook(), super::calc()] {
        let file = file
            .set("/sheet[1]/C5:E7", props! {Key::wire("merge")=>true})
            .must();
        let check = |file: &File, range: &str| {
            let (_, last) = range.split_once(':').unwrap();
            let addr = format!("/sheet[1]/{last}");
            assert_eq!(super::prop(file, &addr, "merge").as_deref(), Some(range));
        };
        let add = |kind, at| {
            file.add("/sheet[1]", NewNode::wire(kind).at(pos(at)))
                .must()
                .file
        };
        check(&add("row", 1), "C6:E8");
        check(&add("col", 2), "D5:F7");
        check(&add("row", 5), "C5:E8");
        check(&add("col", 4), "C5:F7");
        check(&file.remove("/sheet[1]/row[6]").must(), "C5:E6");
        check(&file.remove("/sheet[1]/col[D]").must(), "C5:D7");
        assert_eq!(
            file.remove("/sheet[1]/row[5]")
                .must()
                .query("mergeCell")
                .must()
                .count(),
            0
        );
        assert!(file.move_to("/sheet[1]/col[C]", pos(0)).is_err());
        let items = [5, 6, 8].map(|i| {
            let mut item = BatchItem::new("add");
            item.parent = Some("/sheet[1]".into());
            item.kind = Some("row".into());
            item.index = Some(i);
            item
        });
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = file.batch(items.clone(), mode).must();
            check(edit.file(), "C5:E10");
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .must()
                    .to_bytes()
                    .must(),
                file.to_bytes().must()
            );
        }
    }
}

#[test]
fn disjoint_merges_keep_separate_covered_runs_in_a_batch() {
    use litchi_ops::{BatchItem, BatchMode};
    let file = super::workbook()
        .set(
            "/Sheet1/C5",
            props! { Key::wire("merge")=>"C5:D8,F4:H7,C10:D13" },
        )
        .must();
    let items = [("row", 5), ("row", 6), ("col", 3), ("col", 7)].map(|(kind, index)| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/Sheet1".into());
        item.kind = Some(kind.into());
        item.index = Some(index);
        item
    });
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = file.batch(items.clone(), mode).must();
        for (addr, merge) in [
            ("D6", Some("C5:E10")),
            ("E7", Some("C5:E10")),
            ("F6", None),
            ("H6", Some("G4:J9")),
            ("D13", Some("C12:E15")),
        ] {
            assert_eq!(
                super::prop(edit.file(), &format!("/Sheet1/{addr}"), "merge").as_deref(),
                merge
            );
        }
        assert!(xml(edit.file()).split("</table:table-row>").any(|row| {
            row.contains(r#"table:number-rows-repeated="2""#)
                && row.matches("<table:covered-table-cell").count() >= 4
        }));
    }
}

#[path = "structure/merges.rs"]
mod merges;

#[path = "structure/padding.rs"]
mod padding;

#[test]
fn deleting_the_only_input_identifies_the_range_owner() {
    let names = r#"<table:named-expressions><table:named-range table:name="Revenue" table:base-cell-address="$S.$A$1" table:cell-range-address="$S.$B$2"/></table:named-expressions>"#;
    let validation = r#"<table:content-validations><table:content-validation table:name="Allowed" table:condition="of:cell-content()&gt;[S.$B$2]" table:base-cell-address="S.B1"/></table:content-validations>"#;
    for (before, after, owner) in [("", names, "Revenue"), (validation, "", "Allowed")] {
        let file = input("", before, ROWS, "", after);
        for path in ["/S/row[2]", "/S/col[B]"] {
            let err = file.remove(path).unwrap_err();
            let detail = std::error::Error::source(&err).unwrap().to_string();
            assert!(
                detail.contains(owner) && detail.contains("$B$2"),
                "{detail}"
            );
        }
    }
}

#[test]
fn shift_refusals_offer_a_way_to_resolve_the_problem() {
    let detail = |err: litchi_ops::Error| std::error::Error::source(&err).unwrap().to_string();
    let rows = r#"<table:table-row><table:table-cell table:number-columns-spanned="2"/><table:covered-table-cell><office:annotation/></table:covered-table-cell></table:table-row>"#;
    let file = input("", "", rows, "", "");
    let err = file
        .add("/S", NewNode::wire("row").at(pos(0)))
        .err()
        .unwrap();
    assert!(detail(err).contains("Unmerge"));
    let file = input("", "", ROWS, "", "");
    let err = file
        .add("/S", NewNode::wire("row").at(pos(9)))
        .err()
        .unwrap();
    assert!(detail(err).contains("last stored row"));
    let hidden = packed(&xml(&file).replace(
        r#"table:number-columns-repeated="4""#,
        r#"table:number-columns-repeated="16384" table:visibility="collapse""#,
    ))
    .must();
    let err = hidden
        .add("/S", NewNode::wire("col").at(pos(0)))
        .err()
        .unwrap();
    assert!(detail(err).contains("hidden"));
}

#[test]
fn a_batch_keeps_validation_between_the_rows_it_changes() {
    let rule = r#"<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content()&gt;0" table:base-cell-address="S.A3"/></table:content-validations>"#;
    let validated = r#"<table:table-row><table:table-cell table:content-validation-name="v"/></table:table-row>"#;
    let plain = r#"<table:table-row><table:table-cell/><table:table-cell table:formula="of:=2+3"/><table:table-cell office:value-type="float" office:value="2"/></table:table-row>"#;
    let file = input(
        "",
        rule,
        &format!("{plain}{plain}{validated}{plain}{plain}"),
        "",
        "",
    );
    let mut items = vec![litchi_ops::BatchItem::new("move")];
    items[0].path = Some("/S/row[2]".into());
    items[0].index = Some(4);
    let mut single = file.move_to("/S/row[2]", pos(4)).must();
    for path in ["/S/A4", "/S/C4", "/S/A1"] {
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(litchi_ops::Props::new().with(Key::wire("value"), 5));
        items.push(item);
        single = single.set(path, props! {Key::wire("value")=>5}).must();
    }
    for mode in [
        litchi_ops::BatchMode::Atomic,
        litchi_ops::BatchMode::BestEffort,
    ] {
        let commit = file.batch(&items, mode).must();
        assert!(xml(commit.file()).contains(validated));
        assert_eq!(xml(commit.file()), xml(&single));
        for path in ["/S/A4", "/S/C4", "/S/A1"] {
            assert_eq!(
                super::prop(commit.file(), path, "value"),
                super::prop(&single, path, "value")
            );
        }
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
