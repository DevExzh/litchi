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
    let sheet = xml(&package, CALC)
        .replace("<sheetData/>", data)
        .replace("dimension ref=\"A1\"", "dimension ref=\"A1:C2\"")
        .lines()
        .map(str::trim)
        .collect::<String>();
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

fn apply_with_undo(before: Vec<u8>, item: BatchItem<'_>) -> Vec<u8> {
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
    after
}

fn check(item: BatchItem<'_>) -> OpcPackage {
    let after = apply_with_undo(source(), item);
    let result = litchi_xlsx::Package::from_bytes(&after).unwrap();
    let calc = result.workbook_ref().calculation_metadata().unwrap();
    assert!(calc.properties().unwrap().full_calculation_on_load());
    OpcPackage::from_bytes(&after, Default::default()).unwrap()
}

#[test]
fn removing_a_sheet_keeps_unmarked_power_query_xml_byte_exact() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-connections.xlsx");
    use std::io::{Cursor, Read as _, Write as _};
    const QUERY: &str = "customXml/item1.xml";
    let mut input = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut original = Vec::new();
    for i in 0..input.len() {
        let mut part = input.by_index(i).unwrap();
        if part.name().unwrap() == QUERY {
            part.read_to_end(&mut original).unwrap();
            out.start_file(QUERY, zip::write::SimpleFileOptions::default())
                .unwrap();
            out.write_all(original.strip_prefix(b"\xff\xfe").unwrap())
                .unwrap();
        } else {
            out.raw_copy_file(part).unwrap();
        }
    }
    let before = out.finish().unwrap().into_inner();
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/Sheet1".into());
    let after = apply_with_undo(before, remove);
    let saved = OpcPackage::from_bytes(&after, Default::default()).unwrap();
    let query = PackURI::new(format!("/{QUERY}")).unwrap();
    assert_eq!(saved.get_part(&query).unwrap().blob(), &original[2..]);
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
fn inserting_inside_a_span_clears_only_the_affected_formula_results() {
    let mut add = BatchItem::new("add");
    add.parent = Some("/".into());
    add.kind = Some("sheet".into());
    add.props = Some(litchi_ops::Props::new().with(Key::wire("name"), "Extra"));
    add.after = Some("/Red".into());
    let package = check(add);
    let original = OpcPackage::from_bytes(&source(), Default::default()).unwrap();
    let expected = xml(&original, CALC)
        .replace("<v>11</v>", "")
        .replace("<v>111</v>", "")
        .replace("<v>22</v>", "");
    assert_eq!(xml(&package, CALC), expected);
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

#[test]
#[cfg(all(feature = "xls", feature = "xlsb", feature = "ods"))]
fn a_root_sheet_name_with_spaces_resolves_for_every_workbook_mutation() {
    use litchi_core::FileFormat;
    use litchi_ops::{NewNode, Props};

    for format in [
        FileFormat::Xlsx,
        FileFormat::Xlsb,
        FileFormat::Xls,
        FileFormat::Ods,
        #[cfg(feature = "numbers")]
        FileFormat::Numbers,
    ] {
        let book = litchi_ops::create(format)
            .unwrap()
            .add(
                "/",
                NewNode::wire("sheet").prop(Key::wire("name"), "Sheet 2023"),
            )
            .unwrap()
            .file;
        let rename = Props::new().with(Key::wire("name"), "a b");
        let renamed = book.set("/Sheet 2023", rename.clone()).unwrap();
        renamed.get("/a b").unwrap();
        let removed = renamed.remove("/a b").unwrap();
        assert!(removed.find("/a b").unwrap().is_none());
        let mut set = BatchItem::new("set");
        set.path = Some("/Sheet 2023".into());
        set.props = Some(rename);
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/a b".into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = book.batch([&set, &remove], mode).unwrap();
            assert!(commit.file().find("/sheet[2]").unwrap().is_none());
            let undo = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), book.to_bytes().unwrap());
        }
    }
}

#[test]
fn punctuation_in_a_spaced_sheet_name_is_not_a_selector_operator() {
    let file = open_bytes(source()).unwrap();
    for name in ["O'Brien Sales", "Sales 2023 (2)"] {
        let renamed = file
            .set("/Yellow", props! {Key::wire("name") => name})
            .unwrap();
        let path = format!("/{name}");
        renamed.get(&path).unwrap();
        let removed = renamed.remove(&path).unwrap();
        assert!(removed.find(&path).unwrap().is_none());
    }
}

#[test]
fn changed_utf16_worksheets_publish_as_utf8_and_undo_exactly() {
    use std::io::{Cursor, Read as _, Write as _};
    let bytes = include_bytes!("../../../test-data/ooxml/xlsx/sheet-tab-color.xlsx");
    for (encoding, encode) in ["UTF-16LE", "UTF-16BE"]
        .into_iter()
        .zip([u16::to_le_bytes, u16::to_be_bytes])
    {
        let mut input = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for i in 0..input.len() {
            let mut part = input.by_index(i).unwrap();
            if part.name().unwrap() != &CALC[1..] {
                out.raw_copy_file(part).unwrap();
                continue;
            }
            let mut sheet = String::new();
            part.read_to_string(&mut sheet).unwrap();
            let sheet = sheet.replace("UTF-8",encoding).replace("<sheetData/>",r#"<sheetData><!--前📈--><row r="1"><c r="A1"><f>SUM(Red:Blue!A1)</f></c></row></sheetData>"#);
            out.start_file(&CALC[1..], zip::write::SimpleFileOptions::default())
                .unwrap();
            out.write_all(&sheet.encode_utf16().flat_map(encode).collect::<Vec<_>>())
                .unwrap();
        }
        let before = out.finish().unwrap().into_inner();
        let mut shift = BatchItem::new("remove");
        shift.path = Some("/Green/A1".into());
        shift.props = Some(litchi_ops::Props::new().with(Key::wire("shift"), "up"));
        let after = apply_with_undo(before.clone(), shift);
        let moved = OpcPackage::from_bytes(&after, Default::default()).unwrap();
        assert!(!xml(&moved, CALC).contains("SUM("));
        for (verb, expected) in [("remove", "SUM(Blue!A1)"), ("set", "SUM(First:Blue!A1)")] {
            let mut item = BatchItem::new(verb);
            item.path = Some("/Red".into());
            if verb == "set" {
                item.props = Some(litchi_ops::Props::new().with(Key::wire("name"), "First"));
            }
            let after = apply_with_undo(before.clone(), item);
            let sheet = xml(
                &OpcPackage::from_bytes(&after, Default::default()).unwrap(),
                CALC,
            );
            assert!(
                sheet.contains(expected) && sheet.contains("UTF-8") && sheet.contains("前📈"),
                "{sheet}"
            );
        }
    }
}

#[test]
fn tracked_sheet_rename_warns_by_key_and_keeps_the_visibility_edit() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{ItemResult, Props};
    let original = include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    let file = open_bytes(original.to_vec()).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    let expected = file
        .set("/Sheet1", props! {Key::wire("hidden")=>true})
        .unwrap()
        .to_bytes()
        .unwrap();
    for props in [
        Props::new()
            .with(Key::wire("NaMe"), "Other")
            .with(Key::wire("hidden"), true),
        Props::new()
            .with(Key::wire("hidden"), true)
            .with(Key::wire("NaMe"), "Other"),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some("/Sheet1".into());
        item.props = Some(props);
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert!(error.message().contains("revision history"));
        let single = file.apply_with(&item, &warn).unwrap();
        assert_eq!(single.value().warnings[0].property_wire(), Some("NaMe"));
        assert_eq!(single.file().to_bytes().unwrap(), expected);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = file.batch_with([&item], &warn.mode(mode)).unwrap();
            assert!(
                matches!(&edit.value()[0],ItemResult::Applied(a) if a.changed && a.warnings[0].property_wire()==Some("NaMe"))
            );
            assert_eq!(edit.file().to_bytes().unwrap(), expected);
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                original.as_slice()
            );
        }
    }
}
