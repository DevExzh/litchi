//! What Excel needs in an ODS file and LibreOffice does without.
use super::structure::input;
use super::{Must, NewNode, part, prop, props};
use litchi_ops::Key;

const ROWS: &str =
    r#"<table:table-row table:number-rows-repeated="6"><table:table-cell/></table:table-row>"#;

#[test]
fn a_new_chart_has_a_styles_part() {
    let row = r#"<table:table-row><table:table-cell office:value-type="float" office:value="1"/><table:table-cell office:value-type="float" office:value="2"/></table:table-row>"#;
    let file = input("", "", &row.repeat(2), "", "");
    let chart = NewNode::wire("chart")
        .prop(Key::wire("chartType"), "bar")
        .prop(Key::wire("dataRange"), "S!A1:B2");
    let added = file.add("/S", chart).must();
    let styles = part(&added.file, "Object 1/styles.xml");
    assert!(styles.contains("<office:document-styles "));
    let manifest = part(&added.file, "META-INF/manifest.xml");
    assert!(manifest.contains(r#"full-path="Object 1/styles.xml""#));
    let removed = added.file.remove(added.path).must();
    let manifest = part(&removed, "META-INF/manifest.xml");
    assert!(!manifest.contains("Object 1"), "{manifest}");
}
