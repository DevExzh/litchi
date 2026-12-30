//! Public `File` dispatch for the XLSX unified read adapter.
#![cfg(feature = "xlsx")]

use std::io::{Cursor, Write as _};

use litchi_ops::query::Plan;
use litchi_ops::view::Mode;
use litchi_ops::{File, OpenOptions, SourceMode};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn fixture(names: &str, rows: Option<&str>) -> Vec<u8> {
    let content_types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>"#;
    let root_rels = format!(
        r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="{PACKAGE_REL}/metadata/core-properties" Target="docProps/core.xml"/></Relationships>"#
    );
    let workbook = format!(
        r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>{names}</workbook>"#
    );
    let workbook_rels = format!(
        r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL}/styles" Target="styles.xml"/></Relationships>"#
    );
    let rows = rows.unwrap_or(r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>Score</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Ada</t></is></c><c r="B2"><v>42</v></c></row>"#);
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN}"><dimension ref="A1:B2"/><sheetData>{rows}</sheetData></worksheet>"#
    );
    let styles = format!(
        r#"<styleSheet xmlns="{MAIN}"><numFmts count="0"/><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
    );
    let core = r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Unified XLSX</dc:title></cp:coreProperties>"#;

    let mut output = Cursor::new(Vec::new());
    let mut archive = zip::ZipWriter::new(&mut output);
    let options = zip::write::SimpleFileOptions::default();
    for (name, contents) in [
        ("[Content_Types].xml", content_types.as_bytes()),
        ("_rels/.rels", root_rels.as_bytes()),
        ("xl/workbook.xml", workbook.as_bytes()),
        ("xl/_rels/workbook.xml.rels", workbook_rels.as_bytes()),
        ("xl/worksheets/sheet1.xml", sheet.as_bytes()),
        ("xl/styles.xml", styles.as_bytes()),
        ("docProps/core.xml", core.as_bytes()),
    ] {
        archive
            .start_file(name, options)
            .expect("start package part");
        archive.write_all(contents).expect("write package part");
    }
    archive.finish().expect("finish package");
    output.into_inner()
}

fn files() -> [File; 2] {
    let bytes = fixture("", None);
    [
        litchi_ops::open_bytes(bytes.clone()).expect("source-backed XLSX"),
        litchi_ops::open_bytes_with(
            bytes,
            &OpenOptions::default().source_mode(SourceMode::Eager),
        )
        .expect("eager XLSX"),
    ]
}

#[test]
fn file_dispatches_xlsx_root_get_query_and_view() {
    for file in files() {
        assert_eq!(file.format(), Some(litchi_core::FileFormat::Xlsx));
        assert_eq!(file.root().expect("root").path().to_string(), "/");

        let cell = file.get("/data/a2").expect("canonical cell");
        assert_eq!(cell.path().to_string(), "/sheet[1]/A2");
        assert_eq!(cell.kind().as_str(), "cell");
        assert_eq!(
            cell.view().text().expect("cell text").as_deref(),
            Some("Ada")
        );
        assert_eq!(
            file.get("Data!b2").expect("A1 notation").path().to_string(),
            "/sheet[1]/B2"
        );
        assert!(file.find("/DATA/B3").expect("find").is_some());

        let query = file.query("cell[value=42]").expect("query");
        let matches = query
            .collect::<litchi_ops::Result<Vec<_>>>()
            .expect("matches");
        assert_eq!(matches.len(), 1);
        assert_eq!(matches[0].path().to_string(), "/sheet[1]/B2");

        let text = file.view(Mode::Text).expect("text view");
        assert!(text.contains("=== Sheet: Data ==="));
        assert!(text.contains("A2=Ada"));
        let json = file.view_json(Mode::Outline).expect("outline JSON");
        assert!(
            serde_json::to_string(&json)
                .expect("serialize view")
                .contains("Data")
        );
    }
}

#[test]
fn xlsx_plans_compile_through_the_public_query_entry_point() {
    let plan = Plan::compile(
        &litchi_ops::query::Query::parse("cell[type=Number]").expect("query"),
        litchi_core::FileFormat::Xlsx,
    )
    .expect("XLSX plan");
    for file in files() {
        let matches = file
            .query(&plan)
            .expect("query plan")
            .collect::<litchi_ops::Result<Vec<_>>>()
            .expect("matches");
        assert_eq!(matches.len(), 1);
        assert_eq!(matches[0].path().to_string(), "/sheet[1]/B2");
    }
}

#[test]
fn shared_formula_uses_the_member_with_text_as_its_origin() {
    // The top left belongs to another group. The second group starts at
    // B1 and also has a follower to the left of its master in the next row.
    let rows = r#"<row r="1">
        <c r="A1"><f t="shared" ref="A1:A2" si="0">1</f><v>1</v></c>
        <c r="B1"><f t="shared" ref="A1:C2" si="1">D1+$E$1</f><v>2</v></c>
        <c r="C1"><f t="shared" si="1"/><v>3</v></c></row>
        <row r="2"><c r="A2"><f t="shared" si="1"/><v>4</v></c></row>"#;
    let bytes = fixture("", Some(rows));
    for mode in [SourceMode::Eager, SourceMode::Auto] {
        let book =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::default().source_mode(mode))
                .unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Xlsx)
            .unwrap()
            .batch(book.dump().unwrap().items(), litchi_ops::BatchMode::Atomic)
            .unwrap()
            .into_file();
        assert!(book.view(Mode::Text).unwrap().contains("C1=3"));
        assert!(replay.view(Mode::Text).unwrap().contains("C1==E1+$E$1"));
        assert!(
            serde_json::to_string(&replay.view_json(Mode::Text).unwrap())
                .unwrap()
                .contains("=E1+$E$1")
        );
        for file in [&book, &replay] {
            assert_eq!(file.query("cell[formula]").unwrap().count(), 4);
            for (cell, formula) in [
                ("A1", "1"),
                ("B1", "D1+$E$1"),
                ("C1", "E1+$E$1"),
                ("A2", "C2+$E$1"),
            ] {
                let node = file.get(&format!("/Data/{cell}")).unwrap();
                let view = serde_json::to_value(node.view()).unwrap();
                assert_eq!(view["format"]["formula"], formula, "{cell}");
            }
        }
    }
}

#[test]
fn validation_distinguishes_a_deleted_sheet_from_a_qualified_error_and_quoted_text() {
    for (name, cell, count) in [
        ("#REF!$A$3", "SUM(#REF!A1:B2)", 2),
        ("#REF!#REF!", "#REF!", 1),
        ("'Data'!#REF!$A$3", "Data!#REF!", 1),
        ("#REF!$A:$A", "Data!#REF!", 1),
        ("#REF!", "IF(A1,&quot;#REF!A1&quot;,Data!#REF!)", 0),
        ("'Data'!#REF!", "SUM(#REF!)+1", 0),
    ] {
        let names = format!(
            r#"<definedNames><definedName name="Broken">{name}</definedName></definedNames>"#
        );
        let data = format!(r#"<row r="2"><c r="B2"><f>{cell}</f><v>0</v></c></row>"#);
        let file = litchi_ops::open_bytes(fixture(&names, Some(&data))).unwrap();
        let report = file.validate().unwrap();
        assert_eq!(report.is_valid(), count == 0, "{name}, {cell}");
        assert_eq!(
            report
                .errors()
                .filter(|e| e.code() == "xlsx.formula.deleted_reference")
                .count(),
            count
        );
    }
}

#[test]
fn a_name_requires_a_sheet_qualifier_on_cell_operands() {
    for (name, valid) in [
        ("$A$1:$A$1", false),
        ("SUM(A1)", false),
        ("Data!A1+A1", false),
        ("Data!A1 : A2", true),
        ("!$A$1", true),
        ("SUM(Data!A1)", true),
        ("&quot;A1&quot;", true),
    ] {
        let names = format!(
            r#"<definedNames><definedName name="Example">{name}</definedName></definedNames>"#
        );
        let file = litchi_ops::open_bytes(fixture(&names, None)).unwrap();
        assert_eq!(file.validate().unwrap().is_valid(), valid, "{name}");
    }
}

#[test]
fn text_marks_only_formulas_that_have_no_stored_result() {
    let rows = r#"<row r="1">
        <c r="A1"><f>1+1</f></c>
        <c r="B1" t="inlineStr"><is><t>1+1</t></is></c>
        <c r="C1"><f>1+1</f><v>2</v></c>
        <c r="D1" t="str"><f>""</f><v></v></c>
    </row>"#;
    let book = litchi_ops::open_bytes(fixture("", Some(rows))).unwrap();
    let text = book.view(Mode::Text).unwrap();
    assert!(text.ends_with("A1==1+1\tB1=1+1\tC1=2\tD1="), "{text}");
    let view = serde_json::to_value(book.view_json(Mode::Text).unwrap()).unwrap();
    assert_eq!(
        view["sheets"][0]["rows"][0]["cells"],
        serde_json::json!({"A1": "=1+1", "B1": "1+1", "C1": "2", "D1": ""})
    );
}

#[test]
fn followers_before_the_master_keep_their_caches_without_inventing_a_formula() {
    let rows = r#"<row r="3"><c r="B3"><f t="shared" si="0"/><v>31</v></c></row>
        <row r="4"><c r="B4"><f t="shared" si="0"/><v>32</v></c>
        <c r="C4"><f t="shared" ref="B3:D5" si="0">A1+1</f><v>30</v></c></row>
        <row r="5"><c r="B5"><f t="shared" si="0"/><v>1</v></c></row>"#;
    let book = litchi_ops::open_bytes(fixture("", Some(rows))).unwrap();
    for (at, saved) in [("B3", "31"), ("B4", "32")] {
        let node = book.get(&format!("/Data/{at}")).unwrap();
        let view = serde_json::to_value(node.view()).unwrap();
        assert_eq!(view["text"], saved);
        assert!(view["format"].get("formula").is_none(), "{at}: {view}");
    }
    assert_eq!(book.query("cell[formula]").unwrap().count(), 2);
    #[cfg(all(feature = "conversion", feature = "xls"))]
    {
        use litchi_ops::conversion::{Category, Location, Reason};
        let converted = book.convert_to(litchi_core::FileFormat::Xls).unwrap();
        for row in [2, 3] {
            let at = Location::Cell {
                sheet: 0,
                row,
                column: 1,
            };
            assert!(
                converted
                    .report
                    .findings_in(Category::Formulas)
                    .any(|f| f.location == at && f.reason == Reason::CachedValueOnly)
            );
        }
    }
}
