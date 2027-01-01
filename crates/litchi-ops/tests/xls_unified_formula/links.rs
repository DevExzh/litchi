//! Excel workbook links shared by authored and replayed formulas.

use super::{property, text};
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, create, open_bytes, props};
use litchi_xls::writer::book::{self, Book, Cell, DefinedName, Formula, NameScope, Sheet, Value};

fn set(file: &File, formula: &str) -> litchi_ops::Result<File> {
    file.set("/Sum/A1", props! {Key::wire("FoRmUlA")=>formula})
}

fn cell(row: u32, column: u32, number: f64, formula: Option<&str>) -> Cell {
    Cell {
        row,
        column,
        xf: 0,
        value: Value::Number(number),
        formula: formula.map(|s| Box::new(Formula::parse(s).unwrap())),
    }
}

fn fixture(formula: Option<&str>, cache: f64, bold: bool) -> File {
    let mut data = Sheet::new("Data");
    for i in 0..3 {
        let n = f64::from(i + 1);
        data.cells.push(cell(i, 0, n, None));
        data.cells.push(cell(i, 1, n * 10.0, None));
    }
    let mut sum = Sheet::new("Sum");
    sum.cells.push(cell(0, 0, cache, formula));
    let name = |name: &str, expr: &str, hidden| DefinedName {
        name: name.into(),
        scope: NameScope::Workbook,
        builtin: None,
        function: false,
        hidden,
        formula: Some(litchi_sheet::formula::text::parse(expr).unwrap()),
    };
    let mut book = Book {
        sheets: vec![sum, data, Sheet::new("O'Brien")],
        names: vec![
            name("Rate", "5", false),
            name("Chain", "Rate+1", false),
            name("SecretTax", "8", true),
        ],
        ..Book::default()
    };
    if bold {
        book.styles.fonts.push(book::Font {
            bold: true,
            ..Default::default()
        });
        book.styles.cell_xfs.push(book::Xf {
            font: 1,
            ..Default::default()
        });
        book.sheets[0].cells[0].xf = 1;
    }
    let written = book::write(&book).unwrap();
    assert!(written.findings.is_empty(), "{:?}", written.findings);
    open_bytes(written.package.to_bytes().unwrap()).unwrap()
}

#[test]
fn renamed_functions_enforce_their_own_arity() {
    let source = fixture(None, 0.0, false);
    for formula in [
        "CHISQ.TEST(A1)",
        "T.TEST(1,2,3)",
        "NORM.DIST(1,2,3,4,5)",
        "ODDLYIELD(1,2,3,4,5,6,7,8,9)",
    ] {
        let error = set(&source, formula).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert!(error.message().contains(formula.split('(').next().unwrap()));
    }
}

#[test]
fn spills_are_not_reduced_to_one_cell() {
    let source = fixture(None, 0.0, false);
    for formula in [
        "SEQUENCE(3)",
        "FILTER(B1:B3,A1:A3>1)",
        "UNIQUE(A1:A3)",
        "XLOOKUP(1,A1:A3,B1:C3)",
        "IFERROR(XLOOKUP(2,A1:A3,B1:C3),0)",
        "SORT(A1:A3)+1",
        "TEXTSPLIT(A1,\",\")",
    ] {
        let error = set(&source, formula).unwrap_err();
        assert_eq!(
            error.code(),
            Code::UnsupportedProperty,
            "{formula}: {error}"
        );
        assert_eq!(error.property_wire(), Some("FoRmUlA"));
        assert!(error.message().contains(if formula.starts_with("IFERROR") {
            "XLOOKUP"
        } else {
            formula.split('(').next().unwrap()
        }));
    }
    assert!(set(&source, "XLOOKUP(1,A1:A3,B1:B3)").is_ok());
}

#[test]
fn sheet_operands_are_reusable_and_refusals_identify_the_reference() {
    let source = fixture(None, 0.0, false);
    let updated = set(&source, "SUMIFS(Data!B1:B3,Data!A1:A3,2)").unwrap();
    let bytes = updated.to_bytes().unwrap();
    let display = property(&updated, "/Sum/A1", "formula").unwrap();
    assert!(display.contains("Data") && display.contains("B1:B3"));
    assert_eq!(set(&updated, &display).unwrap().to_bytes().unwrap(), bytes);
    let updated = set(&updated, "IFERROR(EOMONTH('O''Brien'!A1,0),Data!B2)").unwrap();
    assert!(
        property(&updated, "/Sum/A1", "formula")
            .unwrap()
            .contains("O''Brien")
    );
    for (formula, reason) in [
        ("IFERROR(Third!A1,1)", "Third"),
        ("[1]Data!A1", "[1]"),
        ("Table1[a]", "Table1[a]"),
    ] {
        let error = set(&source, formula).unwrap_err();
        assert_eq!(error.property_wire(), Some("FoRmUlA"));
        assert!(error.message().contains(reason), "{error}");
    }
}

#[test]
fn qualified_workbook_name_falls_back_only_on_existing_tabs() {
    let source = fixture(None, 0.0, false);
    let written = set(&source, "Data!Rate+1").unwrap();
    assert_eq!(
        property(&written, "/Sum/A1", "formula").as_deref(),
        Some("Rate+1")
    );
    assert!(set(&source, "Missing!Rate+1").is_err());
}

fn replay(formula: &str, cache: f64, expected: bool) {
    for format in [false, true] {
        let file = fixture(Some(formula), cache, format);
        assert_eq!(text(&file, "/Sum/A1"), cache.to_string(), "{formula}");
        if format {
            assert_eq!(
                property(&file, "/Sum/A1", "font.bold").as_deref(),
                Some("true")
            );
        }
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            let cell = replay.file();
            assert_eq!(
                property(cell, "/Sum/A1", "formula").is_some(),
                expected,
                "{formula}"
            );
            if !expected {
                assert_eq!(text(cell, "/Sum/A1"), cache.to_string(), "{formula}");
            }
            if format {
                assert_eq!(
                    property(cell, "/Sum/A1", "font.bold").as_deref(),
                    Some("true")
                );
            }
        }
    }
}

#[test]
fn dump_binds_later_tabs_before_replaying_formulas() {
    replay("SUMIFS(Data!B1:B3,Data!A1:A3,2)", 20.0, true);
}

#[test]
fn dump_keeps_caches_and_formats_for_unwritable_formulas() {
    replay("IFERROR(Chain,0)", 6.0, false);
    replay("IFERROR(SUM({1,2}),3)", 3.0, false);
}

#[test]
fn hidden_names_are_not_published_by_replay() {
    let formula = "IFERROR(SecretTax,0)";
    let dump = fixture(Some(formula), 8.0, false).dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.property_wire() == Some("formula"))
    );
    assert!(
        !dump
            .items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("namedrange"))
    );
    replay(formula, 8.0, false);
}

#[test]
fn shifting_inputs_keeps_future_functions_and_name_bindings() {
    use litchi_ops::{BatchItem, NewNode, Props};
    let mut source = fixture(None, 0.0, false)
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "LocalRate")
                .prop(Key::wire("scope"), "Sum")
                .prop(Key::wire("ref"), "9"),
        )
        .unwrap()
        .file;
    let cases = [
        ("/Data/D1", "SUMIFS(B1:B3,A1:A3,2)"),
        ("/Data/D2", "IFERROR(EOMONTH(A1,1),0)"),
        ("/Data/D3", "Rate+'Sum'!LocalRate+A1"),
    ];
    for (path, formula) in cases {
        source = source
            .set(path, props! {Key::wire("formula")=>formula})
            .unwrap();
    }
    let before = source.to_bytes().unwrap();
    let mut insert = BatchItem::new("add");
    insert.kind = Some("cell".into());
    insert.parent = Some("/Data/A1:B1".into());
    insert.props = Some(Props::new().with(Key::wire("shift"), "down"));
    let commit = source.apply(insert).unwrap();
    let reopened = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(text(&reopened, "/Data/B2"), "10");
    for (path, _) in cases {
        let original = property(&source, path, "formula").unwrap();
        let expected = original
            .replace("A1:A3", "A2:A4")
            .replace("B1:B3", "B2:B4")
            .replace("A1", "A2");
        assert_eq!(property(&reopened, path, "formula"), Some(expected));
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
}

#[test]
fn unsupported_functions_do_not_suggest_a_different_reference() {
    let source = fixture(None, 0.0, false);
    for formula in ["SEQUENCE(3)", "LET(x,1,x+1)"] {
        let error = set(&source, formula).unwrap_err();
        assert_eq!(error.property_wire(), Some("FoRmUlA"));
        assert_ne!(
            error.suggestion(),
            Some("use a cell range or defined name in this workbook"),
            "{formula}"
        );
    }
}

#[test]
fn dump_keeps_the_cache_when_a_sheet_name_would_shadow_the_operand() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/biff8/shadowed-workbook-name.xls");
    let file = open_bytes(std::fs::read(path).unwrap()).unwrap();
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        let cell = replay.file();
        assert_eq!(property(cell, "/Data/A1", "formula"), None);
        assert_eq!(text(cell, "/Data/A1"), "14");
        assert_eq!(
            property(cell, "/Other/A1", "formula"),
            property(&file, "/Other/A1", "formula")
        );
    }
}

fn replay_with_function_first(
    names: &[(&str, &str, NameScope, bool)],
    cells: Vec<Cell>,
    operands: &[(usize, String)],
    check: impl Fn(&File),
) {
    let mut sheet = Sheet::new("Data");
    sheet.cells = cells;
    sheet.cells.push(cell(8, 5, 0.0, Some("ACOT(1)")));
    let mut book = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    for (name, body, scope, hidden) in
        std::iter::once(("_xlfn.ACOT", "#NAME?", NameScope::Workbook, true))
            .chain(names.iter().copied())
    {
        book.names.push(DefinedName {
            name: name.into(),
            scope,
            builtin: None,
            function: name == "_xlfn.ACOT",
            hidden,
            formula: Some(litchi_sheet::formula::text::parse(body).unwrap()),
        });
    }
    let written = book::write_projected(&book, operands, &[]).unwrap();
    assert!(written.findings.is_empty(), "{:?}", written.findings);
    let source = open_bytes(written.package.to_bytes().unwrap()).unwrap();
    let dump = source.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        check(result.file());
        assert_eq!(
            property(result.file(), "/Data/F9", "formula").as_deref(),
            Some("ACOT(1)")
        );
    }
    assert!(
        dump.warnings()
            .iter()
            .all(|w| !w.message().contains("_xlfn."))
    );
}

#[test]
fn an_omitted_name_after_a_function_does_not_hide_the_previous_name() {
    replay_with_function_first(
        &[
            ("Good", "5", NameScope::Workbook, false),
            ("Bad", "8", NameScope::Workbook, true),
            ("Other", "3", NameScope::Workbook, false),
        ],
        vec![
            cell(0, 0, 9.0, Some("Bad+1")),
            cell(1, 0, 6.0, Some("Good+1")),
        ],
        &[],
        |file| {
            assert_eq!(text(file, "/Data/A1"), "9");
            assert_eq!(
                property(file, "/Data/A2", "formula").as_deref(),
                Some("Good+1")
            );
        },
    );
}

#[test]
fn an_initial_function_preserves_the_index_of_a_shadowed_workbook_name() {
    replay_with_function_first(
        &[
            ("Rate", "13", NameScope::Workbook, false),
            ("Rate", "6", NameScope::Sheet(0), false),
        ],
        vec![cell(0, 0, 14.0, Some("GlobalRate+1"))],
        &[(1, "GlobalRate".into())],
        |file| {
            assert_eq!(property(file, "/Data/A1", "formula"), None);
            assert_eq!(text(file, "/Data/A1"), "14");
        },
    );
}

#[test]
fn missing_operands_go_through_the_replay_encoder() {
    use litchi_sheet::formula::Expr;

    let mut sheet = Sheet::new("Data");
    for (row, formula) in [(0, "NORMSDIST(4)+1"), (1, "1/4")] {
        let mut stored = cell(row, 0, 7.0, Some(formula));
        stored.formula.as_mut().unwrap().expr.walk_mut(&mut |expr| {
            if matches!(expr, Expr::Number(4.0)) {
                *expr = Expr::Missing;
            }
        });
        sheet.cells.push(stored);
    }
    sheet.cells.push(cell(2, 0, 1.0, Some("IF(TRUE,1,)")));
    let written = book::write(&Book {
        sheets: vec![sheet],
        ..Book::default()
    })
    .unwrap();
    assert!(written.findings.is_empty(), "{:?}", written.findings);
    let source = open_bytes(written.package.to_bytes().unwrap()).unwrap();
    assert_eq!(
        property(&source, "/Data/A1", "formula").as_deref(),
        Some("NORMSDIST()+1")
    );
    let dump = source.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for path in ["/Data/A1", "/Data/A2"] {
            assert_eq!(text(result.file(), path), "7");
            assert_eq!(property(result.file(), path, "formula"), None);
        }
        assert_eq!(
            property(result.file(), "/Data/A3", "formula").as_deref(),
            Some("IF(TRUE,1,)")
        );
    }
}

#[test]
fn newer_function_names_ignore_ascii_case() {
    let source = fixture(None, 0.0, false);
    for formula in [
        "acot(1)",
        "aGgReGaTe(14,6,B1:B3,1)",
        "xlookup(1,A1:A3,B1:B3)",
        "SUM(fIlTeR(B1:B3,A1:A3>1))",
    ] {
        let result = set(&source, formula).unwrap();
        assert_eq!(
            property(&result, "/Sum/A1", "formula"),
            Some(formula.to_ascii_uppercase())
        );
        assert_eq!(
            set(&result, formula).unwrap().to_bytes().unwrap(),
            result.to_bytes().unwrap()
        );
    }
}

#[test]
fn thai_functions_and_rtd_are_not_authored_as_future_functions() {
    let source = fixture(None, 0.0, false);
    for f in litchi_sheet::formula::functions::BIFF12_ONLY
        .iter()
        .filter(|f| f.index < 380)
    {
        let args = if f.name == "RTD" { "A1,B1,C1" } else { "5" };
        for prefix in ["", "_xlfn."] {
            let formula = format!("{prefix}{}({args})", f.name);
            let error = set(&source, &formula).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{formula}");
            assert_eq!(error.property_wire(), Some("FoRmUlA"));
            assert!(error.message().contains(f.name));
        }
    }
}

#[test]
fn projected_bahttext_keeps_its_add_in_operand() {
    let mut sheet = Sheet::new("Data");
    sheet.cells.push(cell(0, 0, 0.0, Some("BAHTTEXT(5)")));
    let book = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    let written = book::write_projected(&book, &[], &[]).unwrap();
    let reader = written.package.reader_ref().unwrap();
    assert!(reader.defined_name_records().is_empty());
    let stored = reader.xls_worksheet(0).unwrap().get_cell(0, 0).unwrap();
    assert_eq!(stored.formula_bytes().unwrap()[0], 0x39);
}

#[test]
fn missing_names_keep_their_spelling_and_ordinal_until_defined() {
    use litchi_ops::{BatchItem, Props};
    for source in [create(FileFormat::Xls).unwrap(), fixture(None, 0.0, false)] {
        let before = source.to_bytes().unwrap();
        let path = "/sheet[1]/B8";
        let formula = "IFERROR(FutureTax+税率+futuretax,0)";
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::new().with(Key::wire("FoRmUlA"), formula));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let step = source.batch([item.clone()], mode).unwrap();
            let bytes = step.file().to_bytes().unwrap();
            let changed = open_bytes(bytes.clone()).unwrap();
            let rendered = property(&changed, path, "formula").unwrap();
            assert_eq!(rendered, "IFERROR(FutureTax+税率+FutureTax,0)");
            let same = changed
                .set(path, props! {Key::wire("formula")=>rendered.as_str()})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes);
            let reader = litchi_xls::raw::Reader::new(std::io::Cursor::new(&bytes)).unwrap();
            let names = reader.defined_names();
            let last = &names[names.len() - 2..];
            assert_eq!(last[0].name, "FutureTax");
            assert_eq!(last[1].name, "税率");
            assert!(
                last.iter()
                    .all(|n| !n.hidden && n.formula_tokens.is_empty())
            );
            let dump = changed.dump().unwrap();
            let copy = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(
                property(copy.file(), path, "formula"),
                Some(rendered.clone())
            );
            let defined = changed
                .set("/namedrange[FutureTax]", props! {Key::wire("ref")=>"4"})
                .unwrap();
            assert_eq!(property(&defined, path, "formula"), Some(rendered));
            assert_eq!(
                step.patch()
                    .inverse()
                    .apply(&changed)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
        }
    }
}

#[test]
fn implicit_declarations_cannot_silently_drop_a_name_comment() {
    let book = set(&fixture(None, 0.0, false), "FutureTax+1").unwrap();
    let annotated = book
        .set(
            "/namedrange[FutureTax]",
            props! {Key::wire("comment")=>"awaiting a definition"},
        )
        .unwrap();
    let dump = annotated.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("defined names"))
    );
}

#[test]
fn defining_a_name_later_completes_the_formula_that_uses_it() {
    let source = set(&fixture(None, 0.0, false), "FutureTax*2").unwrap();
    let name = |name: &str| {
        litchi_ops::NewNode::wire("definedname")
            .prop(Key::wire("name"), name.to_owned())
            .prop(Key::wire("ref"), "Data!$A$2")
    };
    let added = source.add("/", name("FUTURETAX")).unwrap();
    let file = added.file;
    let path = added.path.to_string();
    assert_eq!(property(&file, &path, "name").as_deref(), Some("FUTURETAX"));
    assert_eq!(
        property(&file, "/Sum/A1", "formula").as_deref(),
        Some("FUTURETAX*2")
    );
    // Now that the name has a definition, a second one is a duplicate.
    assert!(file.add("/", name("FutureTax")).is_err());
}
