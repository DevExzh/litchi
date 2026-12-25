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
