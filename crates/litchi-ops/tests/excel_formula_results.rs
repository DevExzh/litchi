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

fn binary(file: &File) -> File {
    open_bytes(file.convert_to(FileFormat::Xlsb).unwrap().output).unwrap()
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
fn xlsb_name_chains_local_shadowing_and_sheet_spans() {
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    // Conversion can keep just the value for a scoped or 3-D operand.
    // Supply the two native operands explicitly against the bound catalog.
    let input = binary(&prices());
    let mut opc = OpcPackage::from_bytes(&input.to_bytes().unwrap(), Default::default()).unwrap();
    for (part, workbook) in [
        ("/xl/workbook.bin", true),
        ("/xl/worksheets/sheet2.bin", false),
    ] {
        let part = opc.get_part_mut(&PackURI::new(part).unwrap()).unwrap();
        let mut out = Vec::new();
        let mut encoder = Encoder::new(&mut out, Limits::DEFAULT);
        for r in Records::new(part.blob(), Limits::DEFAULT) {
            let r = r.unwrap();
            let mut p = r.payload().to_vec();
            let mut k = r.kind();
            if workbook && k == kind::EXTERN_SHEET {
                // Add one internal XTI from Sheet1 through Other.
                assert_eq!(p.len(), 4 + 5 * 12);
                p[..4].copy_from_slice(&6u32.to_le_bytes());
                p.extend([0u32, 0, 1].map(u32::to_le_bytes).concat());
            } else if !workbook && k == kind::CELL_REAL && matches!(p[0], 1 | 2) {
                let body: &[u8] = if p[0] == 1 {
                    &[0x43, 3, 0, 0, 0] // PtgName, the local Rate
                } else {
                    &[0x3a, 5, 0, 0, 0, 0, 0, 0, 0, 0x19, 0x10, 0, 0] // SUM of PtgRef3d
                };
                k = kind::FMLA_NUM;
                p.extend(0u16.to_le_bytes());
                p.extend((body.len() as u32).to_le_bytes());
                p.extend(body);
                p.extend(0u32.to_le_bytes());
            }
            encoder.write_record(k, &p).unwrap();
        }
        part.set_blob(out);
    }
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    names(&open_bytes(bytes).unwrap());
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

#[test]
fn a_sort_preserves_permutation_invariant_totals_and_translated_inputs() {
    let f = book(
        r#"<row r="1"><c r="A1" t="str"><v>Price</v></c></row>
        <row r="2"><c r="A2"><v>5</v></c><c r="B2"><f>A2*2</f><v>10</v></c><c r="C2"><f>A2</f><v>5</v></c></row>
        <row r="3"><c r="A3"><v>2</v></c><c r="B3"><f>A3*2</f><v>4</v></c></row>
        <row r="4"><c r="A4"><f>SUM(A2:A3)/COUNT(A2:A3)</f><v>3.5</v></c></row>"#,
        "",
        "",
    );
    let sorted = f
        .set("/Sheet1/A2:B3", props! {Key::wire("sort")=>"A asc"})
        .unwrap();
    assert_eq!(cached(&sorted, "/Sheet1/A4").as_deref(), Some("3.5"));
    assert_eq!(cached(&sorted, "/Sheet1/B2").as_deref(), Some("4"));
    assert_eq!(cached(&sorted, "/Sheet1/C2"), None);
}

#[test]
fn an_insert_preserves_nested_aggregates_but_invalidates_countblank() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>1</v></c></row>
        <row r="2"><c r="A2"><v>2</v></c></row>
        <row r="3"><c r="B3"><f>SUM(A1:A2)*2</f><v>6</v></c>
        <c r="C3"><f>COUNTBLANK(A1:A2)</f><v>0</v></c></row>"#,
        "",
        "",
    );
    let mut add = litchi_ops::BatchItem::new("add");
    add.parent = Some("/Sheet1".into());
    add.kind = Some("row".into());
    add.index = Some(1);
    let after = f.apply(add).unwrap();
    assert_eq!(cached(after.file(), "/Sheet1/B4").as_deref(), Some("6"));
    assert_eq!(cached(after.file(), "/Sheet1/C4"), None);
}

#[test]
fn name_and_sheet_edits_discard_their_readers_in_xlsb() {
    let f = binary(&book(
        r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>3</v></c></row>
        <row r="2"><c r="A2"><v>5</v></c></row>"#,
        r#"<row r="1"><c r="A1"><f>SUM(NArea)</f><v>7</v></c>
        <c r="B1"><f>ROWS(NArea)</f><v>2</v></c>
        <c r="C1"><f>A1*2</f><v>14</v></c>
        <c r="D1"><f>INDIRECT("Sheet1!B1")</f><v>3</v></c>
        <c r="E1"><f>SUM(OtherName)</f><v>3</v></c></row>"#,
        r#"<definedName name="NArea">Sheet1!$A$1:$A$2</definedName><definedName name="OtherName">Sheet1!$B$1</definedName>"#,
    ));
    for (path, key, value, targets) in [
        (
            "/namedrange[NArea]",
            "ref",
            "Sheet1!$A$1",
            &["A1", "B1", "C1"][..],
        ),
        ("/Sheet1", "name", "Changed", &["D1"][..]),
    ] {
        let change = f
            .edit(|tx| tx.set(path, props! {Key::wire(key)=>value}))
            .unwrap();
        for cell in targets {
            let path = format!("/Other/{cell}");
            assert!(cached(&f, &path).is_some(), "{cell}");
            assert!(cached(change.file(), &path).is_none(), "{cell}");
        }
        assert!(cached(change.file(), "/Other/E1").is_some());
        assert_eq!(
            change
                .patch()
                .inverse()
                .apply(change.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            f.to_bytes().unwrap()
        );
    }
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
fn binary_table_sections_match_their_input_rows() {
    let input = include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb"
    );
    // Change only the row selector of Excel's SUM(Table1[Quantity])
    // in Sheet2!B4, keeping the table ID and column operand intact.
    for (kind, reads_second, reads_fourth) in [
        (1, true, true),
        (2, false, false),
        (4, true, true),
        (16, false, true),
    ] {
        let mut opc = OpcPackage::from_bytes(input, Default::default()).unwrap();
        let sheet = opc
            .get_part_mut(&PackURI::new("/xl/worksheets/sheet2.bin").unwrap())
            .unwrap();
        let mut data = sheet.blob().to_vec();
        let at = data
            .windows(6)
            .position(|v| v == [0x18, 0x19, 0, 0, 1, 0])
            .unwrap();
        data[at + 4] |= kind << 2;
        sheet.set_blob(data);
        let mut bytes = Vec::new();
        opc.write_to(&mut bytes).unwrap();
        let file = open_bytes(bytes).unwrap();
        for (at, reads) in [("C2", false), ("B2", reads_second), ("B4", reads_fourth)] {
            let updated = set(&file, &format!("/Sheet1/{at}"));
            assert_eq!(
                cached(&updated, "/Sheet2/B4").is_none(),
                reads,
                "{kind} {at}"
            );
        }
    }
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
        .set("/namedrange[1]", props! {Key::wire("ref")=>"Sheet1!$A$2"})
        .unwrap();
    assert_eq!(cached(&after, "/Sheet1/C1"), None);
    assert_eq!(cached(&after, "/Other/B1").as_deref(), Some("5"));
    assert_eq!(cached(&after, "/Other/C1").as_deref(), Some("7"));
}

#[test]
fn xlsb_offset_reads_the_selected_cell_not_the_entire_sheet() {
    let f = binary(&book(
        r#"<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>OFFSET(A1,1,0)</f><v>5</v></c></row>
        <row r="2"><c r="A2"><v>5</v></c></row>"#,
        "",
        "",
    ));
    let far = set(&f, "/Notes/A1");
    assert_eq!(cached(&far, "/Sheet1/B1").as_deref(), Some("5"));
    assert!(cached(&set(&f, "/Sheet1/A2"), "/Sheet1/B1").is_none());
}

#[test]
fn arithmetic_references_are_followed_through_literals_and_other_operands() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*2</f><v>4</v></c>
        <c r="C1"><f>$B$1+3</f><v>7</v></c><c r="D1"><f>C1+B2</f><v>9</v></c></row>
        <row r="2"><c r="B2"><v>2</v></c></row>"#,
        "",
        "",
    );
    for file in [&f, &binary(&f)] {
        let unrelated = set(file, "/Sheet1/ZZ1");
        let changed = set(file, "/Sheet1/A1");
        for path in ["/Sheet1/B1", "/Sheet1/C1", "/Sheet1/D1"] {
            assert!(cached(&unrelated, path).is_some());
            assert!(cached(&changed, path).is_none());
        }
        assert_eq!(cached(&set(file, "/Sheet1/B2"), "/Sheet1/D1"), None);
    }
}

#[test]
fn moving_a_sort_row_changes_relative_addresses_outside_the_sorted_columns() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>5</v></c>
        <c r="B1"><f>ROW(F14)+1</f><v>15</v></c>
        <c r="C1" t="str"><f>ADDRESS(ROW(Sheet1!D9),2)</f><v>$B$9</v></c></row>
        <row r="3"><c r="A3"><v>2</v></c><c r="B3"><f>COLUMNS(Other!F1:F2)</f><v>1</v></c>
        <c r="C3"><f>ROW(Other!D1)</f><v>1</v></c></row>"#,
        "",
        "",
    );
    let sorted = f
        .set("/Sheet1/A1:C3", props! {Key::wire("sort")=>"A asc"})
        .unwrap();
    for a in ["B1", "C1", "B2", "C2"] {
        assert_eq!(cached(&sorted, &format!("/Sheet1/{a}")), None, "{a}");
    }
}

#[test]
fn known_indirect_addresses_offset_ranges_and_inline_lambda_inputs() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>5</v></c></row>
    <row r="2"><c r="B2"><f>SUM(INDIRECT("Sheet1!A1:A3"))</f><v>5</v></c>
    <c r="C2"><f>INDIRECT("A"&amp;ROW(A2)-1)</f><v>5</v></c></row>
    <row r="3"><c r="C3"><f>SUM(A1:OFFSET(A1,2,0))</f><v>5</v></c>
    <c r="D3"><f>SUM(_xlfn.LAMBDA(_xlpm.a, _xlpm.a * 2)(A1:A2))</f><v>10</v></c></row>"#,
        "",
        "",
    );
    for (at, keep) in [("Z100", true), ("A1", false)] {
        let edited = set(&f, &format!("/Sheet1/{at}"));
        for name in ["B2", "C2", "C3", "D3"] {
            assert_eq!(
                cached(&edited, &format!("/Sheet1/{name}")).is_some(),
                keep,
                "{at} {name}"
            );
        }
    }
}

#[test]
fn inserting_a_sheet_changes_the_binary_sheet_count() {
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    // Conversion does not emit newer function calls. Supply the native
    // PtgName and PtgFuncVar pair for SHEETS() over the bound name.
    let input = binary(&book(
        r#"<row r="1"><c r="A1"><f>CountMyPages</f><v>3</v></c></row>"#,
        "",
        r#"<definedName name="CountMyPages">Sheet1!$B$1</definedName>"#,
    ));
    let mut opc = OpcPackage::from_bytes(&input.to_bytes().unwrap(), Default::default()).unwrap();
    let name = |s: &str| {
        s.encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>()
    };
    let wb = opc
        .get_part_mut(&PackURI::new("/xl/workbook.bin").unwrap())
        .unwrap();
    let mut data = wb.blob().to_vec();
    let before = name("CountMyPages");
    let i = data
        .windows(before.len())
        .position(|b| b == before)
        .unwrap();
    data[i..i + before.len()].copy_from_slice(&name("_xlfn.SHEETS"));
    wb.set_blob(data);
    let uri = PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    let ws = opc.get_part_mut(&uri).unwrap();
    let mut out = Vec::new();
    let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
    for r in Records::new(ws.blob(), Limits::DEFAULT) {
        let r = r.unwrap();
        let mut p = r.payload().to_vec();
        if r.kind() == kind::FMLA_NUM {
            p[18..22].copy_from_slice(&9u32.to_le_bytes());
            p.splice(27..27, [0x42, 1, 0xff, 0]);
        }
        writer.write_record(r.kind(), &p).unwrap();
    }
    ws.set_blob(out);
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    let f = open_bytes(bytes).unwrap();
    let number = |file: &File| {
        let opc = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
        Records::new(opc.get_part(&uri).unwrap().blob(), Limits::DEFAULT)
            .any(|r| r.unwrap().kind() == kind::FMLA_NUM)
    };
    assert!(number(&f));
    let after = f
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "New"))
        .unwrap();
    assert!(!number(&after.file));
    assert!(!number(&f.remove("/Notes").unwrap()));
}

#[test]
fn binary_reference_expressions_follow_static_names_and_extended_sum_ranges() {
    let f = open_bytes(
        include_bytes!("../../../test-data/ooxml/xlsb/line-edit-formulas.xlsb").to_vec(),
    )
    .unwrap();
    let far = set(&f, "/Data/AZX900");
    for name in ["B7", "B13", "B14", "B44", "B47", "B122"] {
        assert!(cached(&far, &format!("/Calc/{name}")).is_some(), "{name}");
    }
    let values = set(&f, "/Data/A6");
    for name in ["B7", "B13"] {
        assert!(
            cached(&values, &format!("/Calc/{name}")).is_none(),
            "{name}"
        );
    }
    let sums = set(&f, "/Data/B6");
    for name in ["B44", "B47"] {
        assert!(cached(&sums, &format!("/Calc/{name}")).is_none(), "{name}");
    }
    assert!(cached(&set(&f, "/Data/A5"), "/Calc/B122").is_none());
}

#[test]
fn simple_intersections_and_implicit_sum_ranges_use_the_cells_excel_reads() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="C1"><f>SUM(A1:B2 B2:B3)</f><v>5</v></c>
        <c r="D1"><f>SUMIF(A1:A2,"&gt;0",B2)</f><v>5</v></c></row>
        <row r="2"><c r="B2"><v>5</v></c></row>"#,
        "",
        "",
    );
    let far = set(&f, "/Sheet1/A3");
    assert!(cached(&far, "/Sheet1/C1").is_some());
    assert!(cached(&far, "/Sheet1/D1").is_some());
    let apart = set(&f, "/Sheet1/B3");
    assert!(cached(&apart, "/Sheet1/C1").is_some());
    assert!(cached(&apart, "/Sheet1/D1").is_none());
    assert!(cached(&set(&f, "/Sheet1/B2"), "/Sheet1/C1").is_none());
}

#[test]
fn adding_a_sheet_keeps_unmodified_formula_text() {
    let f = book(
        r#"<row r="1"><c r="A1"><f>2+1</f><v>3</v></c>
        <c r="B1" t="str"><f>_xlfn.FORMULATEXT(A1)</f><v>=2+1</v></c>
        <c r="C1"><f>_xlfn.SHEETS()</f><v>3</v></c></row>"#,
        "",
        "",
    );
    let added = f
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "New"))
        .unwrap()
        .file;
    assert!(cached(&added, "/Sheet1/B1").is_some());
    assert!(cached(&added, "/Sheet1/C1").is_none());
}

#[path = "excel_formula_results/positions.rs"]
mod positions;

#[path = "excel_formula_results/lookup.rs"]
mod lookup;

#[path = "excel_formula_results/binary.rs"]
mod binary_results;

#[path = "excel_formula_results/pivots.rs"]
mod pivots;
