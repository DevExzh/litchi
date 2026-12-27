//! Projection after a cell, structure or style edit.
use super::{Must, NewNode, comparison, input, part, position, with_parts, workbook, xml};

#[test]
fn ordinary_style_ignores_namespace_declarations_when_reclaiming_padding() {
    let file = workbook();
    let content = xml(&file).replace(
        r#" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2""#,
        "",
    );
    let file = with_parts(&content, &part(&input("", "", "", "", ""), "styles.xml"));
    for (range, kind) in [("A1:XFD1", "col"), ("B1:B1048576", "row")] {
        let added = file
            .add("/Sheet1", comparison(range, "greaterThan", "1", "#FF0000"))
            .must()
            .file;
        added
            .add("/Sheet1", NewNode::wire(kind).at(position(0)))
            .must();
        let removed = added.remove("/Sheet1/cf[1]").must();
        assert!(!xml(&removed).contains("cfpad"));
        removed
            .add("/Sheet1", NewNode::wire(kind).at(position(0)))
            .must();
    }
}
