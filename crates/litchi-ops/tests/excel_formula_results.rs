//! A stored result follows the cells that the formula reads.
#![cfg(all(feature = "xlsx", feature = "xlsb", feature = "conversion"))]

use litchi_core::FileFormat;
use litchi_opc::{OpcPackage, PackURI};
use litchi_ops::{File, Key, NewNode, create, open_bytes, props};

fn book(rows: &str, other: &str, names: &str) -> File {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Notes"))
        .unwrap()
        .file;
    let mut opc = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = opc
        .get_part_mut(&PackURI::new("/xl/workbook.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap().replace(
        "</sheets>",
        &format!("</sheets><definedNames>{names}</definedNames>"),
    );
    part.set_blob(xml.into_bytes());
    for (i, data) in [rows, other].iter().enumerate() {
        let uri = PackURI::new(format!("/xl/worksheets/sheet{}.xml", i + 1)).unwrap();
        opc.get_part_mut(&uri).unwrap().set_blob(format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{data}</sheetData></worksheet>"#
        ).into_bytes());
    }
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    open_bytes(bytes).unwrap()
}

fn cached(file: &File, path: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    assert!(
        node.view().format().unwrap().any(|p| p.key() == "formula"),
        "{path}"
    );
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == "cachedValue")
        .map(|p| p.value().to_string())
}

fn set(file: &File, path: &str) -> File {
    file.set(path, props! {Key::wire("value")=>7}).unwrap()
}

fn prices() -> File {
    book(
        r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>4</v></c><c r="C1"><f>B1*Tax</f><v>8</v></c></row>
    <row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>1</v></c><c r="C2"><f>B2*Tax</f><v>2</v></c></row>"#,
        r#"<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>Rate</f><v>5</v></c><c r="C1"><f>SUM(Sheet1:Other!A1)</f><v>7</v></c></row>"#,
        r#"<definedName name="Rate">Sheet1!$A$1</definedName><definedName name="Tax">Rate</definedName><definedName name="Rate" localSheetId="1">Other!$A$1</definedName>"#,
    )
}

fn names(file: &File) {
    let far = set(file, "/Notes/A1");
    for (at, want) in [("/Sheet1/C1", "8"), ("/Other/B1", "5"), ("/Other/C1", "7")] {
        assert_eq!(cached(&far, at).as_deref(), Some(want), "{at}");
    }
    let changed = set(file, "/Sheet1/A1");
    assert_eq!(cached(&changed, "/Sheet1/C1"), None);
    assert!(cached(&changed, "/Other/B1").is_some());
    assert_eq!(cached(&changed, "/Other/C1"), None);
    let local = set(file, "/Other/A1");
    assert_eq!(cached(&local, "/Other/B1"), None);
    assert_eq!(cached(&local, "/Other/C1"), None);
    assert!(cached(&local, "/Sheet1/C1").is_some());
}

#[test]
fn xlsx_name_chains_local_shadowing_and_sheet_spans() {
    names(&prices());
}

#[test]
fn a_name_based_sort_key_survives_a_note_edit() {
    let file = set(&prices(), "/Notes/A1");
    let sorted = file
        .set("/Sheet1/A1:C2", props! {Key::wire("sort")=>"C asc"})
        .unwrap();
    assert_eq!(
        sorted
            .get("/Sheet1/B1")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("1")
    );
}

#[test]
fn newer_calls_and_constant_offsets_keep_independent_results() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>_xlfn.XLOOKUP(A1,A1:A2,A1:A2)</f><v>2</v></c>
        <c r="C1" t="str"><f>_xlfn.TEXTJOIN(",",TRUE,A1:A2)</f><v>2,3</v></c>
        <c r="D1"><f>OFFSET(A1,1,0)</f><v>3</v></c>
        <c r="E1"><f>CustomFn(A1)</f><v>9</v></c></row><row r="2"><c r="A2"><v>3</v></c></row>"#,
        "",
        "",
    );
    let far = set(&f, "/Notes/A1");
    for path in ["/Sheet1/B1", "/Sheet1/C1", "/Sheet1/D1", "/Sheet1/E1"] {
        assert!(cached(&far, path).is_some(), "{path}");
    }
    let close = set(&f, "/Sheet1/A2");
    for path in ["/Sheet1/B1", "/Sheet1/C1", "/Sheet1/D1"] {
        assert!(cached(&close, path).is_none(), "{path}");
    }
    assert!(cached(&close, "/Sheet1/E1").is_some());
}

fn table() -> File {
    let input = include_bytes!("../../../test-data/ooxml/xlsx/table-sample.xlsx");
    let mut opc = OpcPackage::from_bytes(input, Default::default()).unwrap();
    let sheet = opc
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(sheet.blob()).unwrap().replace(
        "</sheetData>",
        r#"<row r="11">
    <c r="A11"><f>COUNTA(Tabelle1[#All])</f><v>30</v></c>
    <c r="B11"><f>COUNTA(Tabelle1[[#Headers],[Field 2]])</f><v>1</v></c>
    <c r="C11"><f>SUM(Tabelle1[[#Data],[Field 2]])</f><v>10</v></c>
    <c r="D11"><f>COUNTA(Tabelle1)</f><v>20</v></c></row></sheetData>"#,
    );
    sheet.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    open_bytes(bytes).unwrap()
}

fn selectors(file: &File) {
    let far = set(file, "/sheet[1]/Z1");
    for path in ["A11", "B11", "C11", "D11", "F5", "F6", "G6"] {
        assert!(
            cached(&far, &format!("/sheet[1]/{path}")).is_some(),
            "{path}"
        );
    }
    let changed = set(file, "/sheet[1]/D5");
    for path in ["A11", "C11", "D11", "F5", "G6"] {
        assert!(
            cached(&changed, &format!("/sheet[1]/{path}")).is_none(),
            "{path}"
        );
    }
    for path in ["B11", "F6"] {
        assert!(
            cached(&changed, &format!("/sheet[1]/{path}")).is_some(),
            "{path}"
        );
    }
}

#[test]
fn xlsx_table_sections_rows_and_column_spans() {
    selectors(&table());
}

#[test]
fn refresh_keeps_a_named_result_while_clearing_a_dependent_array() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>3</v></c>
        <c r="B1"><f>3+4</f><v>5</v></c>
        <c r="C1"><f t="array" ref="C1:C2">B1*2</f><v>10</v></c>
        <c r="D1"><f>Rate*2</f><v>6</v></c>
        <c r="E1" t="str"><f>_xlfn.FORMULATEXT(B1)</f><v>=3+4</v></c></row>
        <row r="2"><c r="C2"><v>10</v></c></row>"#,
        "",
        r#"<definedName name="Rate">Sheet1!$A$1</definedName>"#,
    );
    let after = f
        .refresh(&litchi_ops::refresh::Options::new().write_cache(true))
        .unwrap();
    assert_eq!(cached(after.file(), "/Sheet1/B1").as_deref(), Some("7"));
    assert_eq!(cached(after.file(), "/Sheet1/C1"), None);
    assert_eq!(cached(after.file(), "/Sheet1/D1").as_deref(), Some("6"));
    assert_eq!(cached(after.file(), "/Sheet1/E1").as_deref(), Some("=3+4"));
}

#[test]
fn only_a_name_whose_definition_changed_loses_its_readers() {
    let f = prices();
    let after = f
        .set(
            "/namedrange[1]",
            props! {Key::wire("ref")=>"Sheet1!$A$2"},
        )
        .unwrap();
    assert_eq!(cached(&after, "/Sheet1/C1"), None);
    assert_eq!(cached(&after, "/Other/B1").as_deref(), Some("5"));
    assert_eq!(cached(&after, "/Other/C1").as_deref(), Some("7"));
}
