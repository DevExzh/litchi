//! Projection after a cell, structure or style edit.
use super::{
    EXT, Key, MAP, Must, NewNode, comparison, input, mapped, part, position, props, with_parts,
    workbook, xml,
};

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
        assert!(!xml(&removed).contains("LitchiMap"));
        if kind == "col" {
            removed
                .add("/Sheet1", NewNode::wire(kind).at(position(0)))
                .must();
        }
    }
}

#[test]
fn deleting_a_sheet_releases_only_its_last_default_style_reference() {
    for run in [
        r#"<table:table-row table:default-cell-style-name='a'><table:table-cell/></table:table-row>"#,
        r#"<table:table-column table:default-cell-style-name='a'/>"#,
    ] {
        let rule = MAP.replace(r#" style:base-cell-address="S.A1""#, "");
        let file = input(&mapped("a", &rule), "", run, EXT, "");
        let other = xml(&file).replace("<table:table-row/>", run);
        let shared = with_parts(&other, &part(&file, "styles.xml"));
        assert!(xml(&shared.remove("/S").must()).contains(&rule));
        assert!(!xml(&file.remove("/S").must()).contains(&rule));
    }
}

#[test]
fn value_only_preserves_a_preexisting_conflict_until_a_style_or_rule_edit() {
    let cell = r#"<table:table-row><table:table-cell table:style-name="a" office:value-type="float" office:value="5"/></table:table-row>"#;
    let stale = MAP.replace("&gt;1", "&gt;9");
    let file = input(&mapped("a", &stale), "", cell, EXT, "");
    let changed = file.set("/S/A1", props! {Key::wire("value")=>6}).must();
    assert!(xml(&changed).contains(&stale));
    let fixed = changed
        .set("/S/cf[1]", props! {Key::wire("value")=>"1"})
        .must();
    assert!(!xml(&fixed).contains(&stale));
    assert!(xml(&fixed).contains(MAP));
}
