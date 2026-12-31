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
            .set("/sheet[1]/F8", props! { Key::wire("value") => 42 })
            .must();
        for (line, next) in [("row[5]", "F7"), ("col[C]", "E8")] {
            let path = format!("/sheet[1]/{line}");
            let single = file.remove(path.as_str()).must();
            assert!(!xml(&single).contains("covered-table-cell"));
            assert!(!xml(&single).contains("heading"));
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
    let out = file.remove("/S/col[C]").must();
    assert_eq!(prop(&out, "/S/B2", "merge").as_deref(), Some("A1:B2"));
    assert_eq!(prop(&out, "/S/C2", "merge"), None);
    assert!(xml(&out).contains(r#"<table:covered-table-cell table:style-name="Good" table:number-columns-repeated="2"/><table:table-cell table:style-name="Good"/>"#));
}
