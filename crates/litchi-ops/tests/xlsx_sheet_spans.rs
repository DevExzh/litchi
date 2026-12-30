//! Sheet ranges across tab changes and durable history.
#![cfg(feature = "xlsx")]

use litchi_opc::{OpcPackage, PackURI};
use litchi_ops::{BatchItem, BatchMode, Code, Key, open_bytes, props};

const BOOK: &str = "/xl/workbook.xml";
const CALC: &str = "/xl/worksheets/sheet1.xml";

fn xml(package: &OpcPackage, path: &str) -> String {
    let part = package.get_part(&PackURI::new(path).unwrap()).unwrap();
    std::str::from_utf8(part.blob()).unwrap().to_owned()
}

fn source() -> Vec<u8> {
    let bytes = include_bytes!("../../../test-data/ooxml/xlsx/sheet-tab-color.xlsx");
    let mut package = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let data = r#"<sheetData><row r="1">
        <c r="A1"><f t="shared" ref="A1:A2" si="0">SUM(Red:Blue!$A1)</f><v>11</v></c>
        <c r="B1"><f t="array" ref="B1">SUM(Red:Yellow!A1)</f><v>111</v></c>
        <c r="C1"><f>2+3</f><v>5</v></c></row>
        <row r="2"><c r="A2"><f t="shared" si="0"/><v>22</v></c></row></sheetData>
        <conditionalFormatting sqref="C1"><cfRule type="expression" priority="1"><formula>SUM(Red:Blue!B1)&gt;1</formula></cfRule></conditionalFormatting>
        <dataValidations count="1"><dataValidation type="custom" sqref="C2"><formula1>SUM(Red:Blue!C1)</formula1></dataValidation></dataValidations>"#;
    let names =
        r#"<definedNames><definedName name="Total">SUM(Red:Blue!D1)</definedName></definedNames>"#;
    let sheet = xml(&package, CALC).replace("<sheetData/>", data);
    let book = xml(&package, BOOK).replace("</sheets>", &format!("</sheets>{names}"));
    package
        .replace_part_payloads(vec![
            (PackURI::new(CALC).unwrap(), sheet.into_bytes()),
            (PackURI::new(BOOK).unwrap(), book.into_bytes()),
        ])
        .unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    bytes
}

fn check(item: BatchItem<'_>) -> OpcPackage {
    let before = source();
    let file = open_bytes(before.clone()).unwrap();
    let after = file.apply(item.clone()).unwrap().file().to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch([&item], mode).unwrap();
        assert_eq!(commit.file().to_bytes().unwrap(), after);
        let undo = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), before);
        assert_eq!(
            commit.patch().apply(&undo).unwrap().to_bytes().unwrap(),
            after
        );
    }
    let result = litchi_xlsx::Package::from_bytes(&after).unwrap();
    let calc = result.workbook_ref().calculation_metadata().unwrap();
    assert!(calc.properties().unwrap().full_calculation_on_load());
    OpcPackage::from_bytes(&after, Default::default()).unwrap()
}

#[test]
fn crossing_depends_on_the_moved_tab_and_reaches_all_formula_owners() {
    for (verb, path, other, short, long) in [
        ("move", "/Red", "/Blue", "Blue", "Red:Yellow"),
        ("move", "/Blue", "/Red", "Red", "Red:Yellow"),
        ("move", "/Red", "/Yellow", "Blue", "Blue:Yellow"),
        ("move", "/Yellow", "/Red", "Red:Blue", "Red:Blue"),
        ("swap", "/Red", "/Blue", "Blue:Red", "Red:Yellow"),
        ("remove", "/Red", "", "Blue", "Blue:Yellow"),
        ("remove", "/Blue", "", "Red", "Red:Yellow"),
    ] {
        let mut item = BatchItem::new(verb);
        item.path = Some(path.into());
        match verb {
            "swap" => item.path2 = Some(other.into()),
            "remove" => {},
            _ if path == "/Red" => item.after = Some(other.into()),
            _ => item.before = Some(other.into()),
        }
        let result = check(item);
        let sheet = xml(&result, CALC);
        assert!(sheet.contains(&format!("SUM({short}!$A1)")));
        let rule = if short.contains(':') {
            short.to_owned()
        } else {
            format!("{short}:{short}")
        };
        for address in ["B1", "C1"] {
            assert!(
                sheet.contains(&format!("SUM({rule}!{address})")),
                "{verb} {path}: {sheet}"
            );
        }
        assert!(sheet.contains(&format!("SUM({long}!A1)")));
        assert!(sheet.contains("<f>2+3</f><v>5</v>"));
        let book = xml(&result, BOOK);
        assert!(book.contains(&format!("SUM({short}!D1)")));
    }
}

#[test]
fn inserting_inside_a_span_recalculates_without_rewriting_the_sheet() {
    let mut add = BatchItem::new("add");
    add.parent = Some("/".into());
    add.kind = Some("sheet".into());
    add.props = Some(litchi_ops::Props::new().with(Key::wire("name"), "Extra"));
    add.after = Some("/Red".into());
    let package = check(add);
    let original = OpcPackage::from_bytes(&source(), Default::default()).unwrap();
    assert_eq!(xml(&package, CALC), xml(&original, CALC));
}

#[test]
fn authored_names_use_excel_utf16_limits_and_reject_tabs_before_writing() {
    let file = open_bytes(source()).unwrap();
    for name in ["x\ty".to_owned(), "📈".repeat(16)] {
        let error = file
            .set("/Red", props! {Key::wire("name")=>name})
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("name"));
    }
    let valid = format!("{}a", "📈".repeat(15));
    file.set("/Red", props! {Key::wire("name")=>valid}).unwrap();
}
