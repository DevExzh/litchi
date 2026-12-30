//! Producer padding at the edges of a full worksheet.
use super::{File, Must, NewNode, pos, xml};
use litchi_ops::{BatchItem, BatchMode};

fn padded(last: &str) -> File {
    let rows = format!(
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="8"/><table:table-cell table:number-columns-repeated="16383"/></table:table-row><table:table-row table:number-rows-repeated="1048574"><table:table-cell table:number-columns-repeated="16384"/></table:table-row><table:table-row><table:table-cell table:number-columns-repeated="16383"/>{last}</table:table-row>"#
    );
    let file = super::input("", "", &rows, "", "");
    let xml = xml(&file).replacen(
        r#"table:number-columns-repeated="4""#,
        r#"table:number-columns-repeated="16384""#,
        1,
    );
    super::packed(&xml).must()
}

#[test]
fn blank_padding_makes_room_for_inserts_on_both_axes() {
    let file = padded("<table:table-cell/>");
    let insert = |kind: &'static str, index| {
        let mut item = BatchItem::new("add");
        item.kind = Some(kind.into());
        item.parent = Some("/S".into());
        item.index = Some(index);
        item
    };
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items = [insert("row", 0), insert("row", 1), insert("col", 0)];
        let edit = file.batch(items, mode).must();
        assert_eq!(
            super::super::prop(edit.file(), "/S/B3", "value").as_deref(),
            Some("8")
        );
        assert!(xml(edit.file()).len() < 4000);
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
    for (kind, at) in [("row", 1048575), ("col", 16383)] {
        file.add("/S", NewNode::wire(kind).at(pos(at))).must();
    }
}

#[test]
fn the_last_cell_is_never_treated_as_padding_when_it_holds_data() {
    let file = padded(r#"<table:table-cell office:value-type="float" office:value="3"/>"#);
    for kind in ["row", "col"] {
        assert!(file.add("/S", NewNode::wire(kind).at(pos(0))).is_err());
    }
}
