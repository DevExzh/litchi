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
