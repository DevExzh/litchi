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
    for kind in ["pie", "doughnut"] {
        let chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), kind)
            .prop(Key::wire("dataRange"), "S!A1:B2");
        let file = file.add("/S", chart).must().file;
        let xml = part(&file, "Object 1/content.xml");
        assert!(xml.contains(r#"<chart:axis chart:dimension="y""#), "{xml}");
        // It is there for Excel alone.
        assert_eq!(prop(&file, "/S/chart[1]", "axisVisible"), None);
        assert_eq!(file.query("axis").must().count(), 1);
    }
    let removed = added.file.remove(added.path).must();
    let manifest = part(&removed, "META-INF/manifest.xml");
    assert!(!manifest.contains("Object 1"), "{manifest}");
}

#[test]
fn a_cell_font_is_written_as_name_and_family() {
    let font = |file: &super::File, name: &'static str| {
        file.set("/S/A1", props! {Key::wire("font.name") => name})
            .must()
    };
    let written = r#"style:font-name="Georgia" fo:font-family="Georgia""#;
    let file = font(&input("", "", ROWS, "", ""), "Georgia");
    assert!(part(&file, "content.xml").contains(written));
    assert_eq!(
        prop(&file, "/S/A1", "font.name").as_deref(),
        Some("Georgia")
    );
    // A style that an older version wrote with the family alone can change.
    let xml = part(&file, "content.xml").replace(r#"style:font-name="Georgia" "#, "");
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer.add_file("content.xml", xml.as_bytes()).unwrap();
    let old = litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must();
    let new = old
        .set("/S/A1", props! {Key::wire("font.bold") => true})
        .must();
    let xml = part(&new, "content.xml");
    assert!(xml.contains(written), "{xml}");
}

#[test]
fn a_hidden_row_gets_a_style() {
    let file = input("", "", ROWS, "", "");
    let hidden = file
        .set("/S/row[3]", props! {Key::wire("hidden") => true})
        .must();
    let xml = part(&hidden, "content.xml");
    let (_, tag) = xml.split_once(r#"table:visibility="collapse""#).unwrap();
    assert!(!tag.is_empty());
    let row = xml.split("<table:table-row").nth(2).unwrap();
    assert!(row.contains(r#"table:style-name="LitchiLayout1""#), "{xml}");
    assert_eq!(prop(&hidden, "/S/row[3]", "height"), None);
    // Hiding it again changes nothing.
    let again = hidden
        .set("/S/row[3]", props! {Key::wire("hidden") => true})
        .must();
    assert_eq!(again.to_bytes().must(), hidden.to_bytes().must());
    // A row that an older version hid gets the style.
    let rows =
        r#"<table:table-row table:visibility="collapse"><table:table-cell/></table:table-row>"#;
    let old = input("", "", rows, "", "");
    let new = old
        .set("/S/row[1]", props! {Key::wire("hidden") => true})
        .must();
    assert!(part(&new, "content.xml").contains(r#"table:style-name="LitchiLayout1""#));
}

#[test]
fn a_row_of_a_flat_file_without_styles_can_be_hidden() {
    let flat = r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet><table:table table:name="S"><table:table-row><table:table-cell/></table:table-row></table:table></office:spreadsheet></office:body></office:document>"#;
    let hidden = litchi_ops::open_bytes(flat.as_bytes().to_vec())
        .must()
        .set("/S/row[1]", props! {Key::wire("hidden") => true})
        .must();
    let xml = String::from_utf8(hidden.to_bytes().must()).unwrap();
    let row = r#"<table:table-row table:visibility="collapse">"#;
    assert_eq!(xml, flat.replace("<table:table-row>", row));
}

#[test]
fn a_shape_has_a_path() {
    for (name, kind) in [
        ("rect", "rectangle"),
        ("roundRect", "round-rectangle"),
        ("ellipse", "ellipse"),
        ("triangle", "isosceles-triangle"),
        ("star5", "star5"),
    ] {
        let shape = NewNode::wire("shape").prop(Key::wire("geometry"), name);
        let added = input("", "", ROWS, "", "").add("/S", shape).must();
        let xml = part(&added.file, "content.xml");
        assert!(xml.contains(&format!(r#"draw:type="{kind}""#)));
        let (_, path) = xml.split_once(r#"draw:enhanced-path=""#).unwrap();
        // Every equation that the path names is there.
        let path = path.split('"').next().unwrap();
        for word in path.split(' ').filter(|word| word.starts_with("?f")) {
            assert!(xml.contains(&format!(r#"draw:name="{}""#, &word[1..])));
        }
        assert_eq!(
            prop(&added.file, "/S/shape[1]", "geometry").as_deref(),
            Some(name)
        );
    }
}

#[test]
fn the_formula_of_a_validation_has_semicolons_between_arguments() {
    let validation = |formula: &'static str| {
        NewNode::wire("dataValidation")
            .prop(Key::wire("ref"), "A1:A3")
            .prop(Key::wire("type"), "custom")
            .prop(Key::wire("formula1"), formula)
    };
    let file = input("", "", ROWS, "", "");
    let added = file.add("/S", validation("AND(A1>1,B1<2)")).must();
    let xml = part(&added.file, "content.xml");
    let wanted = r#"table:condition="of:is-true-formula(AND([.A1]&gt;1;[.B1]&lt;2))""#;
    assert!(xml.contains(wanted), "{xml}");
    // What a read reports writes the same.
    let path = "/S/dataValidation[1]";
    let read = prop(&added.file, path, "formula1").unwrap();
    assert_eq!(read, "AND(A1>1,B1<2)");
    let set = added
        .file
        .set(path, props! {Key::wire("formula1") => read})
        .must();
    assert_eq!(set.to_bytes().must(), added.file.to_bytes().must());
}

#[test]
fn cell_conditions_have_a_standard_map_and_a_calc_rule() {
    let file = super::workbook();
    let added = file
        .add(
            "/Sheet1/A1:A2",
            NewNode::wire("cf")
                .prop(Key::wire("type"), "cellIs")
                .prop(Key::wire("operator"), "greaterThan")
                .prop(Key::wire("value"), "1")
                .prop(Key::wire("fill"), "#FFFF00"),
        )
        .must();
    let xml = part(&added.file, "content.xml");
    assert_eq!(xml.matches("<style:map ").count(), 1);
    assert!(xml.contains(r#"style:condition="of:cell-content()&gt;1""#));
    assert!(xml.contains(r#"calcext:value="&gt;1""#));
    assert_eq!(xml.matches(r#"table:style-name="Litchi_Map_"#).count(), 2);
    assert_eq!(added.file.query("cf").must().count(), 1);
    let dump = added.file.dump().must();
    assert_eq!(dump.warnings().len(), 1);
    assert!(
        dump.warnings()[0]
            .message()
            .contains("conditional formatting on /sheet[1]")
    );
    let set = props! {Key::wire("value")=>"2",Key::wire("ref")=>"A2:A3"};
    let changed = added.file.set("/Sheet1/cf[1]", set.clone()).must();
    let xml = part(&changed, "content.xml");
    assert_eq!(xml.matches("<style:map ").count(), 1);
    assert!(xml.contains(r#"style:condition="of:cell-content()&gt;2""#));
    assert!(
        !xml.split_once("</table:table-row>")
            .unwrap()
            .0
            .contains(r#"table:style-name="Litchi_Map_"#)
    );
    assert_eq!(
        changed.to_bytes().must(),
        changed.set("/Sheet1/cf[1]", set).must().to_bytes().must()
    );
    let removed = changed.remove("/Sheet1/cf[1]").must();
    let xml = part(&removed, "content.xml");
    assert!(!xml.contains("Litchi_Map_"));
    assert!(!xml.contains("<style:map"));
}
