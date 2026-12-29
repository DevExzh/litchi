//! A point override replaces the entire shape or marker in Office.
use super::*;
use std::io::{Cursor, Read};

const PATH: &str = "/Sheet1/chart[1]";

fn xml(file: &File) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut text = String::new();
    zip.by_name("xl/charts/chart1.xml")
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

#[test]
fn an_automatic_series_keeps_its_marker_size_when_given_a_symbol() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let chart = NewNode::wire("chart")
        .prop(Key::wire("chartType"), "combo")
        .prop(Key::wire("data"), "Sales:4,8,5,3;Plan:2,3,4,5")
        .prop(Key::wire("comboTypes"), "column,line")
        .prop(Key::wire("secondaryAxis"), "2");
    let source = blank.add("/Sheet1", chart.clone()).unwrap().file;
    let changed = source
        .apply(set(PATH, &[("series2.marker", "square")]))
        .unwrap();
    let part = xml(changed.file());
    assert!(part.contains(r#"<c:symbol val="square"/><c:size val="9"/>"#));
    let added = blank
        .add("/Sheet1", chart.prop(Key::wire("series2.marker"), "square"))
        .unwrap();
    assert_eq!(xml(&added.file), part);
    assert!(changed.file().dump().unwrap().warnings().is_empty());
}

#[test]
fn missing_points_explain_the_value_position() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let node = NewNode::wire("chart").prop(Key::wire("data"), "Sales:4,8,5,3");
    let key = "Point5.Color";
    let file = blank.add("/Sheet1", node.clone()).unwrap().file;
    for error in [
        blank
            .add("/Sheet1", node.prop(Key::wire(key), "FF0000"))
            .unwrap_err(),
        file.apply(set(PATH, &[(key, "FF0000")])).unwrap_err(),
    ] {
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::UnsupportedProperty, Some(key))
        );
        assert!(
            error.message().contains("no value at this position"),
            "{error}"
        );
    }
}
