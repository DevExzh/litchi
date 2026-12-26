//! Formulas in cells, validations and conditions: what the file stores for
//! each input, and that setting what a read returns changes nothing.
//!
//! OpenFormula keeps its meaning. Only what Excel alone can have written is
//! translated: `;` between arguments leaves arrays and known functions alone.
use super::structure::input;
use super::{File, Must, NewNode, part, prop};
use litchi_ops::{BatchItem, BatchMode, Key, Props};

/// A formula as written and as stored in a cell, and in a rule if that
/// differs. The sheets `S`, `It's` and `a,b` hold row × column in A1:C4;
/// `RowTwo` is `S.$A$2:$C$2`.
const FORMULAS: &[(&str, &str, Option<&str>)] = &[
    // OpenFormula: arrays and functions stay.
    (
        "SUMPRODUCT({1;2;3};$A$1:$C$1)",
        "SUMPRODUCT({1;2;3};[.$A$1:.$C$1])",
        None,
    ),
    (
        "INDEX({10;20;30};$A$1;$A$3)",
        "INDEX({10;20;30};[.$A$1];[.$A$3])",
        None,
    ),
    ("SUM({1;2|3;4})", "SUM({1;2|3;4})", None),
    ("SUM({1;2|3;4};$A$1)", "SUM({1;2|3;4};[.$A$1])", None),
    ("SUM({1|2};$A$1)", "SUM({1|2};[.$A$1])", None),
    ("SUM({1;2})", "SUM({1;2})", None),
    ("SUM({1;2;3}*$A$1:$C$1)", "SUM({1;2;3}*[.$A$1:.$C$1])", None),
    ("MATCH($A$1;{1;2;3};0)", "MATCH([.$A$1];{1;2;3};0)", None),
    (
        "VLOOKUP($A$2;{1;10|2;20};2;0)",
        "VLOOKUP([.$A$2];{1;10|2;20};2;0)",
        None,
    ),
    ("CEILING($A$1*-7;-2)", "CEILING([.$A$1]*-7;-2)", None),
    ("CEILING($A$1*-7;-2;1)", "CEILING([.$A$1]*-7;-2;1)", None),
    ("FLOOR($A$1*-7;-2)", "FLOOR([.$A$1]*-7;-2)", None),
    ("FDIST($A$1;2;3)", "FDIST([.$A$1];2;3)", None),
    ("FINV(0.5;$A$2;3)", "FINV(0.5;[.$A$2];3)", None),
    (
        "IF($A$1=1;\"its; {1,2}\";\"it's\")",
        "IF([.$A$1]=1;\"its; {1,2}\";\"it's\")",
        None,
    ),
    ("SUM([.$A$1:.$A$3];{1;2})", "SUM([.$A$1:.$A$3];{1;2})", None),
    ("[$'It''s'.$A$2]+1", "[$'It''s'.$A$2]+1", None),
    (
        "SUM(S.$A$2:$A$4;$A$1)",
        "SUM(S.$A$2:$A$4;$A$1)",
        Some("SUM(S.$A$2:$A$4;[.$A$1])"),
    ),
    // Excel: everything is translated.
    (
        "SUMPRODUCT({1;2;3},$A$1:$A$3)",
        "SUMPRODUCT({1|2|3};[.$A$1:.$A$3])",
        None,
    ),
    (
        "INDEX({10,20,30},$A$1,$A$3)",
        "INDEX({10;20;30};[.$A$1];[.$A$3])",
        None,
    ),
    ("SUM({1,2;3,4})", "SUM({1;2|3;4})", None),
    ("SUM({1,2;3,4};$A$1)", "SUM({1;2|3;4};[.$A$1])", None),
    (
        "CEILING($A$1*-7,-2)",
        "COM.MICROSOFT.CEILING([.$A$1]*-7;-2)",
        None,
    ),
    (
        "FLOOR($A$1*-7,-2)",
        "COM.MICROSOFT.FLOOR([.$A$1]*-7;-2)",
        None,
    ),
    ("FDIST($A$1,2,3)", "LEGACY.FDIST([.$A$1];2;3)", None),
    (
        "IF($A$1=1,\"it's, {1;2}\",0)",
        "IF([.$A$1]=1;\"it's, {1;2}\";0)",
        None,
    ),
    (
        "SUM(($A$1:$A$2,$B$1:$B$2),1)",
        "SUM(([.$A$1:.$A$2]~[.$B$1:.$B$2]);1)",
        None,
    ),
    ("SUM($A:$A,2)", "SUM([.$A:.$A];2)", None),
    ("NORM.S.INV($A$1/4)", "LEGACY.NORMSINV([.$A$1]/4)", None),
    (
        "CONCAT($A$1;$B$1)",
        "COM.MICROSOFT.CONCAT([.$A$1];[.$B$1])",
        None,
    ),
    ("STDEV.S(A1:A4)", "STDEV([.A1:.A4])", None),
    ("var.s(A1:A4)", "VAR([.A1:.A4])", None),
    (
        "_xlfn.PERCENTILE.INC(A1:A4,0.5)",
        "PERCENTILE([.A1:.A4];0.5)",
        None,
    ),
    (
        "IF(A1,STDEV.P(A1:A4),VAR.P(B1:B4))",
        "IF([.A1];STDEVP([.A1:.A4]);VARP([.B1:.B4]))",
        None,
    ),
    // The names of sheets.
    (
        "'It''s'!$A$2+1",
        "[$'It''s'.$A$2]+1",
        Some("['It''s'.$A$2]+1"),
    ),
    ("SUM('a,b'!$A$1:$A$2,1)", "SUM([$'a,b'.$A$1:.$A$2];1)", None),
    (
        "SUM('a,b'!$A$1:$A$2;1)",
        "SUM([$'a,b'.$A$1:.$A$2];1)",
        Some("SUM(['a,b'.$A$1:.$A$2];1)"),
    ),
];

/// The same `!` after a name that a range has, and a sheet in quotes.
const INTERSECTIONS: &[(&str, &str)] = &[
    (
        "IF($A$1=1;SUM(RowTwo!$A$1:$A$4);\"its\")",
        "IF($A$1=1;SUM(RowTwo!$A$1:$A$4);\"its\")",
    ),
    (
        "IF($A$1=1;SUM(RowTwo!$A$1:$A$4);\"it's\")",
        "IF($A$1=1;SUM(RowTwo!$A$1:$A$4);\"it's\")",
    ),
    (
        "IF($A$1=1,SUM(RowTwo!$A$1:$A$4),\"it's\")",
        "IF([.$A$1]=1;SUM(RowTwo![.$A$1:.$A$4]);\"it's\")",
    ),
    (
        "'It''s'!$A$1+SUM(RowTwo!$A$1:$A$4)",
        "[$'It''s'.$A$1]+SUM(RowTwo!$A$1:$A$4)",
    ),
    (
        "SUM('It''s'!$A$1,RowTwo!$A$1:$A$4)",
        "SUM([$'It''s'.$A$1];RowTwo![.$A$1:.$A$4])",
    ),
];

const RULES: [(&str, &str, &str); 2] = [
    ("dataValidation", "custom", "formula1"),
    ("conditionalFormatting", "formula", "formula"),
];

fn workbook() -> File {
    let row = |row: usize| {
        let cell = |column: usize| {
            let value = row * column;
            format!(r#"<table:table-cell office:value-type="float" office:value="{value}"/>"#)
        };
        format!(
            "<table:table-row>{}</table:table-row>",
            (1..4).map(cell).collect::<String>()
        )
    };
    let rows: String = (1..5).map(row).collect();
    let more = format!(
        r#"<table:table table:name="It's">{rows}</table:table><table:table table:name="a,b">{rows}</table:table><table:named-expressions><table:named-range table:name="RowTwo" table:base-cell-address="$S.$A$1" table:cell-range-address="$S.$A$2:.$C$2"/></table:named-expressions>"#
    );
    input("", "", &rows, "", &more)
}

fn text(xml: &str) -> String {
    xml.replace("&apos;", "'")
        .replace("&quot;", "\"")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&amp;", "&")
}

fn set(path: String, key: String, formula: String) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([(key, formula)]));
    item
}

#[test]
fn a_cell_keeps_or_translates_a_formula() {
    let cases = FORMULAS
        .iter()
        .map(|(written, stored, _)| (*written, *stored))
        .chain(INTERSECTIONS.iter().copied());
    let file = workbook();
    let mut items = Vec::new();
    for (row, (written, stored)) in cases.enumerate() {
        let single = file
            .apply(set("/S/F9".into(), "formula".into(), written.into()))
            .must();
        let single = single.into_file();
        let xml = text(&part(&single, "content.xml"));
        assert!(
            xml.contains(&format!("table:formula=\"of:={stored}\"")),
            "{written} is not {stored}: {xml}"
        );
        assert_eq!(
            prop(&single, "/S/F9", "formula")
                .unwrap()
                .trim_start_matches("of:="),
            if written.starts_with("CONCAT(") {
                "CONCAT([.$A$1];[.$B$1])"
            } else {
                stored
            }
        );
        items.push((
            set(format!("/S/F{}", row + 1), "formula".into(), written.into()),
            stored,
        ));
    }
    let batch = file
        .batch(items.iter().map(|item| &item.0), BatchMode::Atomic)
        .must();
    let xml = text(&part(batch.file(), "content.xml"));
    for (_, stored) in &items {
        assert!(
            xml.contains(&format!("table:formula=\"of:={stored}\"")),
            "{stored}"
        );
    }
    unchanged(batch.file());
}

#[test]
fn a_rule_keeps_or_translates_a_formula() {
    let file = workbook();
    for (written, cell, rule) in FORMULAS {
        let stored = rule.unwrap_or(cell);
        for (kind, rule, key) in RULES {
            let node = NewNode::wire(kind)
                .prop(Key::wire("type"), rule)
                .prop(Key::wire("ref"), "A1:A3")
                .prop(Key::wire(key), format!("{written}>1"));
            let added = file.add("/S", node).must();
            let xml = text(&part(&added.file, "content.xml"));
            assert!(
                xml.contains(&format!("({stored}>1)\"")),
                "{written} is not {stored}: {xml}"
            );
            unchanged(&added.file);
            // What a read returns makes the same rule elsewhere.
            let read = prop(&added.file, &added.path.to_string(), key).unwrap();
            let node = NewNode::wire(kind)
                .prop(Key::wire("type"), rule)
                .prop(Key::wire("ref"), "A1:A3")
                .prop(Key::wire(key), read.clone());
            let xml = text(&part(&file.add("/S", node).must().file, "content.xml"));
            let relative = |text: &str| text.replace("[$", "[");
            assert!(
                relative(&xml).contains(&relative(&format!("({stored}>1)\""))),
                "{read} is not {stored}: {xml}"
            );
        }
    }
}

#[test]
fn a_rule_of_another_program_stays_as_it_is() {
    for formula in [
        "[$'It''s'.$A$1]>0",
        "COUNTIF([$'a,b'.$A$1:.$A$3];1)>0",
        "SUM({1;2|3;4})>1",
        "SUM({1|2})>1",
        "SUM({1;2})>1",
        "SUM({1|2};[.$A$1])>1",
        "SUM([.1:.2])>1",
        "SUM([$S.$A$1:$'It''s'.$B$2];1)>1",
        "['file:///a.ods'#$S.$A$1]>1",
        "FDIST([.$A$1];2;3)>0.4",
        "CEILING([.$A$1];2)>1",
        "AND( [.$A$1]>1 ;TRUE())",
        "STDEV.S([.$A$1:.$A$3])>1",
        "[.$A$1]={1;2}",
        "$'a,b'.$A$1>1",
    ] {
        let escaped = formula.replace('>', "&gt;");
        let before = format!(
            r#"<table:content-validations><table:content-validation table:name="v" table:condition="of:is-true-formula({escaped})" table:base-cell-address="S.A1"/></table:content-validations>"#
        );
        let rows = r#"<table:table-row><table:table-cell table:content-validation-name="v"/></table:table-row>"#;
        let rules = format!(
            r#"<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="S.A1:S.A1"><calcext:condition calcext:apply-style-name="Good" calcext:value="formula-is({escaped})" calcext:base-cell-address="S.A1"/></calcext:conditional-format></calcext:conditional-formats>"#
        );
        unchanged(&input("", &before, rows, &rules, ""));
    }
}

#[test]
fn the_formulas_of_all_spreadsheet_fixtures_stay_as_they_are() {
    fn collect(folder: &std::path::Path, found: &mut Vec<std::path::PathBuf>) {
        for entry in std::fs::read_dir(folder).unwrap() {
            let path = entry.unwrap().path();
            if path.is_dir() {
                collect(&path, found);
            } else if path
                .extension()
                .is_some_and(|end| end == "ods" || end == "fods")
            {
                found.push(path);
            }
        }
    }
    let mut found = Vec::new();
    collect(
        &std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data"),
        &mut found,
    );
    assert!(!found.is_empty());
    let mut formulas = 0;
    for path in found {
        // Files that are encrypted or broken on purpose have no formulas.
        let Ok(file) = litchi_ops::open(&path) else {
            continue;
        };
        let flat = path.extension().is_some_and(|end| end == "fods");
        formulas += unchanged(&if flat {
            packaged(&path).unwrap_or(file)
        } else {
            file
        });
    }
    assert!(formulas > 150, "{formulas}");
}

/// A flat document as a package, because rules of a flat one cannot be set.
fn packaged(path: &std::path::Path) -> litchi_ops::Result<File> {
    let xml = std::fs::read_to_string(path).unwrap();
    let xml = xml.replacen("<office:document", "<office:document-content", 1);
    // Charts in the document have the same end tag.
    let (xml, _) = xml.rsplit_once("</office:document>").unwrap();
    let xml = format!("{xml}</office:document-content>");
    super::structure::packed(&xml)
}

/// Set every formula of the file to what a read returns, and count them.
fn unchanged(file: &File) -> usize {
    let cells = formulas(file, "cell", &["formula"]);
    let mut rules = formulas(file, "dataValidation", &["formula1", "formula2"]);
    rules.extend(formulas(file, "cf", &["formula", "value", "value2"]));
    let items: Vec<_> = rules
        .iter()
        .map(|(path, key, value)| set(path.clone(), key.clone(), value.clone()))
        .collect();
    // A condition with several rules takes no edit.
    let after = file.batch(&items, BatchMode::BestEffort).must();
    assert!(
        after.file().to_bytes().must() == file.to_bytes().must(),
        "{rules:?}"
    );
    // Not every sheet takes an edit, so the cells go to a new one.
    let items: Vec<_> = cells
        .iter()
        .enumerate()
        .map(|(row, (_, key, value))| set(format!("/S/F{}", row + 1), key.clone(), value.clone()))
        .collect();
    let after = workbook().batch(&items, BatchMode::Atomic).must();
    let after = formulas(after.file(), "cell", &["formula"]);
    let values = |cells: &[(String, String, String)]| {
        let values = cells.iter().map(|(_, _, value)| value.clone());
        values.collect::<Vec<_>>()
    };
    assert_eq!(values(&cells), values(&after));
    cells.len() + rules.len()
}

/// The path, the property and the value of each formula that a read returns.
fn formulas(file: &File, kind: &str, keys: &[&str]) -> Vec<(String, String, String)> {
    let mut found = Vec::new();
    // A flat document has no rules here.
    for node in file.query(kind).into_iter().flatten().flatten() {
        for prop in node.view().format().must() {
            if keys.contains(&prop.key()) {
                found.push((
                    node.path().to_string(),
                    prop.key().to_owned(),
                    prop.value().to_string(),
                ));
            }
        }
    }
    found
}

#[test]
fn excel_extension_names_are_shown_only_when_they_replay() {
    for (source, expected) in [
        ("PERCENTILE.EXC(A1:A4,0.5)", "PERCENTILE.EXC([.A1:.A4];0.5)"),
        ("NORM.S.DIST(1,TRUE)", "NORM.S.DIST(1;TRUE())"),
        ("STDEV.S(A1:A4)", "of:=STDEV([.A1:.A4])"),
        ("STDEV(A1:A4)", "of:=STDEV([.A1:.A4])"),
        (
            "of:=COM.MICROSOFT.UNKNOWN(5)",
            "of:=COM.MICROSOFT.UNKNOWN(5)",
        ),
    ] {
        let item = |text: &str| set("/S/F1".into(), "formula".into(), text.into());
        let file = workbook().apply(item(source)).must().into_file();
        assert_eq!(prop(&file, "/S/F1", "formula").as_deref(), Some(expected));
        let again = file.apply(item(expected)).must().into_file();
        assert_eq!(again.to_bytes().must(), file.to_bytes().must());
    }
}

#[test]
fn nested_excel_extensions_keep_openformula_arguments_and_replay() {
    let text = r#"IF([.A1]>0;CONCAT("Line ";[.A1]);"")"#;
    let file = workbook()
        .apply(set(
            "/S/F1".into(),
            "formula".into(),
            r#"IF(A1>0,CONCAT("Line ",A1),"")"#.into(),
        ))
        .must()
        .into_file();
    assert_eq!(prop(&file, "/S/F1", "formula").as_deref(), Some(text));
    let again = file
        .apply(set("/S/F1".into(), "formula".into(), text.into()))
        .must()
        .into_file();
    assert_eq!(file.to_bytes().must(), again.to_bytes().must());
}

#[test]
fn nested_extensions_leave_opaque_arguments_and_mixed_spellings_alone() {
    for (stored, read) in [
        (
            r#"of:=COM.MICROSOFT.CONCAT("COM.MICROSOFT.IFS(";COM.MICROSOFT.CONCAT([.A1];"x"))"#,
            r#"CONCAT("COM.MICROSOFT.IFS(";CONCAT([.A1];"x"))"#,
        ),
        (
            "of:=COM.MICROSOFT.CONCAT([.A1];CONCAT([.B1]))",
            "of:=COM.MICROSOFT.CONCAT([.A1];CONCAT([.B1]))",
        ),
        (
            "of:=IF([.A1];COM.MICROSOFT.UNKNOWN([.B1]);0)",
            "of:=IF([.A1];COM.MICROSOFT.UNKNOWN([.B1]);0)",
        ),
        (
            "of:=COM.MICROSOFT.CONCAT(['file:///Book.ods'#$S.A1])",
            "of:=COM.MICROSOFT.CONCAT(['file:///Book.ods'#$S.A1])",
        ),
    ] {
        let item = |f: &str| set("/S/F1".into(), "formula".into(), f.into());
        let file = workbook().apply(item(stored)).must().into_file();
        assert_eq!(prop(&file, "/S/F1", "formula").as_deref(), Some(read));
        let again = file.apply(item(read)).must().into_file();
        assert_eq!(again.to_bytes().must(), file.to_bytes().must());
    }
}
