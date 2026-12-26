//! ODS cell maps and the sheet rules they represent.
use super::{File, Must, NewNode, part, prop, props, reopen, structure::input, workbook};
use litchi_ops::Key;

fn comparison(range: &str, op: &str, value: &str, fill: &str) -> NewNode<'static> {
    NewNode::wire("cf")
        .prop(Key::wire("type"), "cellIs")
        .prop(Key::wire("ref"), range.to_owned())
        .prop(Key::wire("operator"), op.to_owned())
        .prop(Key::wire("value"), value.to_owned())
        .prop(Key::wire("fill"), fill.to_owned())
}

fn xml(file: &File) -> String {
    part(file, "content.xml")
}

#[test]
fn cell_conditions_have_a_standard_map_and_a_calc_rule() {
    let added = workbook()
        .add(
            "/Sheet1",
            comparison("A1:A2", "greaterThan", "1", "#FFFF00"),
        )
        .must()
        .file;
    let content = xml(&added);
    assert_eq!(content.matches("<style:map ").count(), 1);
    assert!(content.contains(r#"style:condition="of:cell-content()&gt;1""#));
    assert!(content.contains(r#"calcext:value="&gt;1""#));
    assert_eq!(content.matches(r#"table:style-name="LitchiMap"#).count(), 2);
    assert_eq!(added.query("cf").must().count(), 1);
    let set = props! {Key::wire("value")=>"2",Key::wire("ref")=>"A2:A3"};
    let changed = added.set("/Sheet1/cf[1]", set.clone()).must();
    let content = xml(&changed);
    assert_eq!(content.matches("<style:map ").count(), 1);
    assert!(content.contains(r#"style:condition="of:cell-content()&gt;2""#));
    assert!(
        !content
            .split_once("</table:table-row>")
            .unwrap()
            .0
            .contains("table:style-name")
    );
    assert_eq!(
        changed.to_bytes().must(),
        changed.set("/Sheet1/cf[1]", set).must().to_bytes().must()
    );
    let removed = changed.remove("/Sheet1/cf[1]").must();
    assert!(!xml(&removed).contains("<style:map"));
    assert!(!xml(&removed).contains("LitchiMap"));
}

#[test]
fn map_only_styles_are_editable_rules_on_the_runs_using_them() {
    let styles = r#"<style:style style:name="ce7" style:family="table-cell"><style:map style:apply-style-name="Good" style:base-cell-address="$S.$A$1" style:condition="cell-content()&gt;22"/></style:style>"#;
    let rows = r#"<table:table-row table:number-rows-repeated="6"><table:table-cell table:style-name="ce7" table:number-columns-repeated="2"/></table:table-row>"#;
    let file = input(styles, "", rows, "", "");
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(file.query("cf").must().count(), 1);
        assert_eq!(prop(&file, "/S/cf[1]", "ref").as_deref(), Some("A1:B6"));
        assert_eq!(prop(&file, "/S/cf[1]", "value").as_deref(), Some("22"));
        let changed = file
            .set("/S/cf[1]", props! {Key::wire("value")=>"43"})
            .must();
        let content = xml(&changed);
        assert!(!content.contains("&gt;22"));
        assert_eq!(content.matches("&gt;43").count(), 2);
        for original in [&file, &changed] {
            let removed = original.remove("/S/cf[1]").must();
            assert!(!xml(&removed).contains("<style:map"));
            assert_eq!(removed.query("cf").must().count(), 0);
        }
    }
}
