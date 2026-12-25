//! The cell the formula of a conditional format over several areas counts
//! from: the smallest row and column over all areas, as Excel stores it.
#![cfg(all(feature = "ods", feature = "xls", feature = "xlsb", feature = "xlsx"))]

use litchi_core::FileFormat;
use litchi_ops::{File, Key, NewNode, create, open_bytes, props};
use std::io::Read as _;

fn part(file: &File, name: &str) -> Vec<u8> {
    let bytes = file.to_bytes().unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut out = Vec::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_end(&mut out)
        .unwrap();
    out
}

fn prop(file: &File, key: &str) -> String {
    file.get("/Sheet1/cf[1]")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .unwrap()
        .value()
        .to_string()
}

fn add(format: FileFormat, kind: &str, key: &str, value: &str) -> File {
    create(format)
        .unwrap()
        .set("/Sheet1/A1", props! { Key::wire("value") => 1 })
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("cf")
                .prop(Key::wire("type"), kind)
                .prop(Key::wire("ref"), "B3:C6 F1:G2")
                .prop(Key::wire(key), value),
        )
        .unwrap()
        .file
}

/// Whether an operand names the cell its formula is evaluated at: a relative
/// reference (of either value class) without an offset.
fn names_itself(bytes: &[u8], row_bytes: usize) -> bool {
    [0x2c, 0x4c].iter().any(|kind| {
        let mut token = vec![*kind];
        token.resize(row_bytes + 1, 0);
        token.extend([0, 0xc0]);
        holds(bytes, &token)
    })
}

fn holds(bytes: &[u8], pattern: &[u8]) -> bool {
    bytes.windows(pattern.len()).any(|w| w == pattern)
}

#[test]
fn text_rules_name_the_corner_around_all_areas() {
    let file = add(FileFormat::Xlsx, "containsText", "text", "BAC");
    let xml = part(&file, "xl/worksheets/sheet1.xml");
    assert!(holds(&xml, b"SEARCH(&quot;BAC&quot;,B1)"));
    // A reference without an offset: the formula names its own cell.
    let file = add(FileFormat::Xls, "containsText", "text", "BAC");
    let xls = file.to_bytes().unwrap();
    assert!(names_itself(&xls, 2));
    let file = add(FileFormat::Xlsb, "containsText", "text", "BAC");
    let sheet = part(&file, "xl/worksheets/sheet1.bin");
    assert!(names_itself(&sheet, 4));
}

#[test]
fn formulas_count_from_the_corner_around_all_areas() {
    let file = add(FileFormat::Xls, "formula", "formula", "B1>5");
    assert!(names_itself(&file.to_bytes().unwrap(), 2));
    assert_eq!(prop(&file, "formula"), "(B1>5)");
    let file = add(FileFormat::Xlsb, "formula", "formula", "B1>5");
    let sheet = part(&file, "xl/worksheets/sheet1.bin");
    assert!(names_itself(&sheet, 4));
    assert_eq!(prop(&file, "formula"), "(B1>5)");
    let file = add(FileFormat::Ods, "formula", "formula", "B1>5");
    let xml = part(&file, "content.xml");
    assert!(
        holds(&xml, br#"calcext:base-cell-address="$Sheet1.$B$1""#)
            || holds(&xml, br#"calcext:base-cell-address="Sheet1.B1""#)
    );
    assert_eq!(prop(&file, "formula"), "B1>5");
}

/// LibreOffice counts from the first cell of one area and names that cell.
#[test]
fn an_ods_formula_is_stated_for_the_corner() {
    let ours = add(FileFormat::Ods, "formula", "formula", "B1>5");
    let xml = String::from_utf8(part(&ours, "content.xml")).unwrap();
    let theirs = xml
        .replace("Sheet1.B1", "Sheet1.B3")
        .replace("$Sheet1.$B$1", "$Sheet1.$B$3")
        .replace("[.B1]", "[.B3]");
    assert_ne!(theirs, xml);
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(ours.to_bytes().unwrap())).unwrap();
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let entry = archive.by_index_raw(index).unwrap();
        if entry.name().unwrap() == "content.xml" {
            writer
                .start_file("content.xml", zip::write::SimpleFileOptions::default())
                .unwrap();
            std::io::Write::write_all(&mut writer, theirs.as_bytes()).unwrap();
        } else {
            writer.raw_copy_file(entry).unwrap();
        }
    }
    let file = open_bytes(writer.finish().unwrap().into_inner()).unwrap();
    assert_eq!(prop(&file, "formula"), "B1>5");

    // The value `get` reports leaves the formula and its base cell alone.
    let same = file
        .set("/Sheet1/cf[1]", props! { Key::wire("formula") => "B1>5" })
        .unwrap();
    let xml = String::from_utf8(part(&same, "content.xml")).unwrap();
    assert_eq!(xml, theirs);
    // A new formula counts from the corner.
    let changed = file
        .set("/Sheet1/cf[1]", props! { Key::wire("formula") => "B1>6" })
        .unwrap();
    let xml = String::from_utf8(part(&changed, "content.xml")).unwrap();
    assert!(xml.contains("[.B1]") && !xml.contains("[.B3]"));
    assert_eq!(prop(&changed, "formula"), "B1>6");
}
