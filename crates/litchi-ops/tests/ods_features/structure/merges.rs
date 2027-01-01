//! Removing the first line dissolves the merge. Covered cells can share
//! a run with a neighbouring merge whose anchor survives the edit.
use super::super::{calc, prop, reopen, workbook};
use super::{Key, Must, input, props, xml};
use litchi_ops::{BatchItem, BatchMode, ItemResult};

#[test]
fn deleting_an_anchor_releases_its_cells_in_both_batch_modes() {
    for file in [workbook(), calc()] {
        let file = file
            .set("/sheet[1]/C5:E7", props! { Key::wire("merge") => true })
            .must()
            .set("/sheet[1]/C5", props! { Key::wire("value") => "heading" })
            .must()
            .set("/sheet[1]/G6", props! { Key::wire("value") => 17 })
            .must()
            .set("/sheet[1]/F8", props! { Key::wire("value") => 42 })
            .must();
        assert!(file.move_to("/sheet[1]/row[6]", super::pos(4)).is_err());
        for (line, next, side) in [("row[5]", "F7", "G5"), ("col[C]", "E8", "F6")] {
            let path = format!("/sheet[1]/{line}");
            let single = file.remove(path.as_str()).must();
            assert!(!xml(&single).contains("covered-table-cell"));
            assert!(!xml(&single).contains("heading"));
            assert_eq!(
                prop(&single, &format!("/sheet[1]/{side}"), "value").as_deref(),
                Some("17")
            );
            let mut remove = BatchItem::new("remove");
            remove.path = Some(path.into());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let edit = file.batch([&remove], mode).must();
                assert!(matches!(&edit.value()[0], ItemResult::Applied(a) if a.changed));
                let reopened = reopen(edit.file(), true);
                assert_eq!(xml(&reopened), xml(&single));
                assert_eq!(
                    prop(&reopened, &format!("/sheet[1]/{next}"), "value").as_deref(),
                    Some("42")
                );
                reopened
                    .set("/sheet[1]/C5", props! { Key::wire("value") => "new" })
                    .must();
                let restored = edit.patch().inverse().apply(edit.file()).must();
                assert_eq!(restored.to_bytes().must(), file.to_bytes().must());
            }
        }
    }
}

#[test]
fn one_covered_run_can_belong_to_two_different_merges() {
    let rows = r#"<table:table-row><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2"/><table:covered-table-cell/><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2"/><table:covered-table-cell/></table:table-row><table:table-row><table:covered-table-cell table:style-name="Good" table:number-columns-repeated="4"/></table:table-row>"#;
    let file = input("", "", rows, "", "");
    let moved = file.move_to("/S/col[B]", super::pos(3)).must();
    assert_eq!(prop(&moved, "/S/C2", "merge").as_deref(), Some("B1:C2"));
    assert!(xml(&moved).contains(r#"<table:covered-table-cell table:style-name="Good" table:number-columns-repeated="3"/><table:table-cell table:style-name="Good"/>"#));
    let out = file.remove("/S/col[C]").must();
    assert_eq!(prop(&out, "/S/B2", "merge").as_deref(), Some("A1:B2"));
    assert_eq!(prop(&out, "/S/C2", "merge"), None);
    assert!(xml(&out).contains(r#"<table:covered-table-cell table:style-name="Good" table:number-columns-repeated="2"/><table:table-cell table:style-name="Good"/>"#));
}

#[test]
fn moving_a_covered_line_out_shortens_the_merge_and_frees_the_moved_cells() {
    for file in [workbook(), calc()] {
        let file = file
            .set("/sheet[1]/C5:E7", props! { Key::wire("merge") => true })
            .must()
            .set("/sheet[1]/D9", props! { Key::wire("value") => 42 })
            .must()
            .set("/sheet[1]/G6", props! { Key::wire("value") => 42 })
            .must();
        for (path, index, merge, free, moved) in [
            ("row[6]", 0, "C6:E7", "C1", "G1"),
            ("row[6]", 8, "C5:E6", "C9", "G9"),
            ("col[D]", 0, "D5:E7", "A5", "A9"),
            ("col[D]", 6, "C5:D7", "G5", "G9"),
        ] {
            let mut item = BatchItem::new("move");
            item.path = Some(format!("/sheet[1]/{path}").into());
            item.index = Some(index);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let edit = file.batch([&item], mode).must();
                let out = reopen(edit.file(), true);
                assert_eq!(prop(&out, "/sheet[1]/D6", "merge").as_deref(), Some(merge));
                assert_eq!(
                    prop(&out, &format!("/sheet[1]/{moved}"), "value").as_deref(),
                    Some("42")
                );
                out.set(
                    format!("/sheet[1]/{free}").as_str(),
                    props! { Key::wire("value") => 1 },
                )
                .must();
                let restored = edit.patch().inverse().apply(edit.file()).must();
                assert_eq!(restored.to_bytes().must(), file.to_bytes().must());
            }
        }
    }
}

#[test]
fn hidden_contents_return_after_unmerge() {
    let rows = r#"<table:table-row xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><table:table-cell table:number-columns-spanned="4" office:value-type="string"><text:p>Heading</text:p></table:table-cell><table:covered-table-cell office:value-type="float" office:value="12"><text:p>12</text:p></table:covered-table-cell><table:covered-table-cell table:formula="of:=[.B1]+10" office:value-type="float" office:value="22"><text:p>22</text:p></table:covered-table-cell><table:covered-table-cell office:value-type="string"><text:p>Hidden</text:p></table:covered-table-cell></table:table-row>"#;
    let file = input("", "", rows, "", "");
    let original = file.to_bytes().must();
    assert_eq!(prop(&file, "/S/C1", "value"), None);
    assert_eq!(prop(&file, "/S/C1", "merge").as_deref(), Some("A1:D1"));
    assert_eq!(file.query("cell").must().count(), 1);
    assert!(!file.text().must().contains("Hidden"));
    let dump = file.dump().must();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("hidden cell contents"))
    );
    assert!(
        !serde_json::to_string(dump.items())
            .unwrap()
            .contains("Hidden")
    );
    let same = file
        .set("/S/A1:D1", props! {Key::wire("merge")=>true})
        .must();
    assert_eq!(same.to_bytes().must(), original);
    let edited = file
        .set("/S/A1:D1", props! {Key::wire("style")=>"Good"})
        .must();
    let edited = reopen(&edited, true);
    assert!(xml(&edited).contains("Hidden"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut item = BatchItem::new("remove");
        item.path = Some("/S/mergeCell[1]".into());
        let commit = edited.batch([&item], mode).must();
        let book = reopen(commit.file(), true);
        assert_eq!(prop(&book, "/S/B1", "value").as_deref(), Some("12"));
        assert_eq!(
            prop(&book, "/S/C1", "formula").as_deref(),
            Some("of:=[.B1]+10")
        );
        assert_eq!(prop(&book, "/S/D1", "value").as_deref(), Some("Hidden"));
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .must()
                .to_bytes()
                .must(),
            edited.to_bytes().must()
        );
    }
    let changed = file.set("/S/B1", props! {Key::wire("value")=>7}).must();
    let shown = changed
        .set("/S/A1:D1", props! {Key::wire("merge")=>false})
        .must();
    assert_eq!(prop(&shown, "/S/B1", "value").as_deref(), Some("7"));
    assert_eq!(prop(&shown, "/S/C1", "cachedValue"), None);
    assert_eq!(prop(&shown, "/S/D1", "value").as_deref(), Some("Hidden"));
    let deleted = file.remove("/S/col[A]").must();
    assert_eq!(prop(&deleted, "/S/A1", "value").as_deref(), Some("12"));
    assert_eq!(
        prop(&deleted, "/S/B1", "formula").as_deref(),
        Some("of:=[.A1]+10")
    );
    assert_eq!(prop(&deleted, "/S/C1", "value").as_deref(), Some("Hidden"));
}
