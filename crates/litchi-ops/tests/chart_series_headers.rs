//! A chart made from a range names its series by their header cells.
#![cfg(all(feature = "xlsx", feature = "xlsb"))]

use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File, Key, NewNode, Props, create, open_bytes, props};

const FORMATS: [FileFormat; 2] = [FileFormat::Xlsx, FileFormat::Xlsb];
const FIRST: &str = "/Sheet1/chart[1]/series[1]";
const SECOND: &str = "/Sheet1/chart[1]/series[2]";

fn workbook(format: FileFormat, second: &str) -> File {
    let mut file = create(format).unwrap();
    for (cell, value) in [
        ("A1", "Region"),
        ("B1", "Q1 & more"),
        ("C1", second),
        ("A2", "1"),
        ("B2", "3"),
        ("C2", "4"),
        ("A3", "2"),
        ("B3", "5"),
        ("C3", "6"),
    ] {
        if !value.is_empty() {
            file = file
                .set(
                    &format!("/Sheet1/{cell}"),
                    props! { Key::wire("value") => value },
                )
                .unwrap();
        }
    }
    file
}

fn add(file: &File, more: &[(&'static str, &'static str)]) -> File {
    let mut chart = NewNode::wire("chart").prop(Key::wire("dataRange"), "Sheet1!A1:C3");
    for (key, value) in more {
        chart = chart.prop(Key::wire(*key), *value);
    }
    let file = file.add("/Sheet1", chart).unwrap().file;
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let mut format = node.view().format().unwrap();
    format
        .find(|prop| prop.key() == key)
        .map(|prop| prop.value().to_string())
}

#[test]
fn series_names_refer_to_their_header_cells() {
    for format in FORMATS {
        for kind in ["column", "line", "pie", "scatter", "bubble"] {
            let range = if kind == "bubble" {
                "A1:C3"
            } else {
                "Sheet1!A1:C3"
            };
            let file = workbook(format, "Q2");
            let chart = NewNode::wire("chart")
                .prop(Key::wire("dataRange"), range)
                .prop(Key::wire("chartType"), kind);
            // A bubble chart may need another shape of range.
            let Ok(added) = file.add("/Sheet1", chart) else {
                assert_eq!(kind, "bubble");
                continue;
            };
            let file = open_bytes(added.file.to_bytes().unwrap()).unwrap();
            let reference = prop(&file, FIRST, "nameRef");
            assert_eq!(
                reference.as_deref(),
                Some("Sheet1!$B$1"),
                "{format:?} {kind}"
            );
            assert_eq!(prop(&file, FIRST, "name").as_deref(), Some("Q1 & more"));
        }
        let file = add(&workbook(format, "Q2"), &[]);
        assert_eq!(
            prop(&file, SECOND, "nameRef").as_deref(),
            Some("Sheet1!$C$1")
        );
        assert_eq!(prop(&file, SECOND, "name").as_deref(), Some("Q2"));
        assert_eq!(file.query("series[name=Q2]").unwrap().count(), 1);
    }
}

#[test]
fn a_typed_name_takes_the_place_of_the_reference() {
    for format in FORMATS {
        let typed = NewNode::wire("chart")
            .prop(Key::wire("series1.name"), "Typed")
            .prop(Key::wire("series1.values"), "1,2");
        let typed = create(format).unwrap().add("/Sheet1", typed).unwrap().file;
        assert_eq!(prop(&typed, FIRST, "name").as_deref(), Some("Typed"));
        assert_eq!(prop(&typed, FIRST, "nameRef"), None);

        let file = add(&workbook(format, "Q2"), &[]);
        assert_eq!(
            prop(&file, SECOND, "nameRef").as_deref(),
            Some("Sheet1!$C$1")
        );

        // The name that the header shows changes nothing.
        let same = file
            .set(SECOND, props! { Key::wire("name") => "Q2" })
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());

        let mut set = BatchItem::new("set");
        set.path = Some(SECOND.into());
        set.props = Some(Props::new().with(Key::wire("name"), "A < B"));
        let named = file.batch([set], BatchMode::Atomic).unwrap();
        let read = open_bytes(named.file().to_bytes().unwrap()).unwrap();
        assert_eq!(prop(&read, SECOND, "name").as_deref(), Some("A < B"));
        assert_eq!(prop(&read, SECOND, "nameRef"), None);
        assert_eq!(prop(&read, SECOND, "values").as_deref(), Some("4,6"));
        let undone = named.patch().inverse().apply(named.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}

#[test]
fn another_chart_type_keeps_the_references() {
    for format in FORMATS {
        let file = add(&workbook(format, "Q2"), &[]);
        let file = file
            .set(
                "/Sheet1/chart[1]",
                props! { Key::wire("chartType") => "line" },
            )
            .unwrap();
        for (path, cell) in [(FIRST, "Sheet1!$B$1"), (SECOND, "Sheet1!$C$1")] {
            assert_eq!(prop(&file, path, "nameRef").as_deref(), Some(cell));
        }
    }
}

#[test]
fn an_empty_header_gives_no_reference() {
    for format in FORMATS {
        let file = add(&workbook(format, ""), &[]);
        assert_eq!(
            prop(&file, FIRST, "nameRef").as_deref(),
            Some("Sheet1!$B$1")
        );
        assert_eq!(prop(&file, SECOND, "nameRef"), None, "{format:?}");
    }
}
