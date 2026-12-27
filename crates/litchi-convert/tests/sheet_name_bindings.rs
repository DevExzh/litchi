//! Differential coverage for indexed and lexical name operands. The output
//! oracle gives each declaration a cell of its own and recalculates those
//! cells with the evaluator, independently of the converter's name table.
#![cfg(feature = "sheet")]

use litchi_convert::{Category, Error, FileFormat, Location, OnLoss, Options, convert};
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_sheet::formula::{CellRef, Expr, Reference, SheetScope, Target, text};
use litchi_xlsb::{
    builder::{Builder, Worksheet},
    formula::{ParsedFormula, Token},
};
use std::io::Cursor;

fn number(v: &CellValue) -> f64 {
    match v {
        CellValue::Int(i) => *i as f64,
        CellValue::Float(n) => *n,
        v => panic!("expected number, got {v:?}"),
    }
}

const TABS: [&str; 2] = ["East", "West"];

#[derive(Debug, Clone, Copy)]
struct Case {
    shadow: usize,
    builtin: bool,
    local: bool,
    nested: bool,
}
impl Case {
    fn bare(self) -> &'static str {
        if self.builtin {
            "Criteria"
        } else {
            "MarginFactor"
        }
    }
    fn spelling(self) -> &'static str {
        if self.builtin {
            "_xlnm.Criteria"
        } else {
            "MarginFactor"
        }
    }
    fn lexical(self) -> String {
        if self.local {
            format!("{}!{}", TABS[self.shadow], self.spelling())
        } else {
            self.spelling().into()
        }
    }
    fn expected(self, source: FileFormat, sheet: usize) -> f64 {
        let lexical_sheet = if self.nested { 0 } else { sheet };
        if self.local || (source == FileFormat::Xlsx && self.shadow == lexical_sheet) {
            7.
        } else {
            14.
        }
    }
    fn xlsx(self) -> Vec<u8> {
        use litchi_xlsx::authoring as x;
        let mut book = x::Workbook::default();
        let operand = self.lexical();
        for (name, scope, builtin, formula) in [
            (self.bare(), x::NameScope::Workbook, self.builtin, "13"),
            (
                self.bare(),
                x::NameScope::Sheet(self.shadow),
                self.builtin,
                "6",
            ),
            (
                "FirstAlias",
                x::NameScope::Workbook,
                false,
                operand.as_str(),
            ),
            ("SecondAlias", x::NameScope::Workbook, false, "FirstAlias"),
        ] {
            book.names.push(x::DefinedName {
                name: name.into(),
                scope,
                builtin: builtin.then_some(x::BuiltinName::Criteria),
                hidden: false,
                function: false,
                comment: None,
                formula: Some(text::parse(formula).unwrap()),
            });
        }
        for (i, name) in TABS.iter().enumerate() {
            let mut sheet = x::Sheet::new(*name);
            let operand = if self.nested { "SecondAlias" } else { &operand };
            sheet.cells.push(x::Cell {
                row: 0,
                column: 0,
                xf: 0,
                value: x::Value::Number(self.expected(FileFormat::Xlsx, i)),
                formula: Some(Box::new(x::Formula {
                    expr: text::parse(&format!("{operand}+1")).unwrap(),
                    kind: x::FormulaKind::Normal,
                })),
            });
            book.sheets.push(sheet);
        }
        x::write(&book, &x::Options::default()).unwrap()
    }
    fn native(self, source: FileFormat) -> Vec<u8> {
        let base = if self.local { 2u32 } else { 1 };
        let selected = if self.nested { 4 } else { base };
        let ptg = |index: u32| {
            let mut tokens = vec![0x43];
            tokens.extend(index.to_le_bytes());
            tokens
        };
        if source == FileFormat::Xlsb {
            use litchi_xlsb::named_ranges::Definition;
            let mut book = Builder::new();
            for (name, scope, builtin, body) in [
                (self.bare(), None, self.builtin, vec![0x1e, 13, 0]),
                (
                    self.bare(),
                    Some(self.shadow as u32),
                    self.builtin,
                    vec![0x1e, 6, 0],
                ),
                ("FirstAlias", None, false, ptg(base)),
                ("SecondAlias", None, false, ptg(3)),
            ] {
                let d = Definition::new(name.into(), scope).with_formula(body);
                if builtin {
                    book.add_builtin_named_range(d);
                } else {
                    book.add_named_range(d);
                }
            }
            let mut tokens = ptg(selected);
            tokens.extend([0x1e, 1, 0, 3]);
            for (i, name) in TABS.iter().enumerate() {
                let mut sheet = Worksheet::new(*name);
                sheet.set_cell_formula_binary(
                    0,
                    0,
                    CellValue::Float(self.expected(source, i)),
                    ParsedFormula {
                        rgce: tokens.clone(),
                        rgcb: vec![],
                    },
                    false,
                    0,
                );
                book.add_worksheet(sheet);
            }
            return book.build().unwrap().to_bytes().unwrap();
        }
        use litchi_xls::writer::book as x;
        let mut book = x::Book::default();
        for (name, scope, builtin, body) in [
            (self.bare(), x::NameScope::Workbook, self.builtin, "13"),
            (
                self.bare(),
                x::NameScope::Sheet(self.shadow),
                self.builtin,
                "6",
            ),
            ("FirstAlias", x::NameScope::Workbook, false, "SecondAlias"),
            ("SecondAlias", x::NameScope::Workbook, false, "FirstAlias"),
        ] {
            book.names.push(x::DefinedName {
                name: name.into(),
                scope,
                builtin: builtin.then_some(litchi_xls::BuiltInName::Criteria),
                hidden: false,
                function: false,
                formula: Some(text::parse(body).unwrap()),
            });
        }
        for (i, name) in TABS.iter().enumerate() {
            let mut sheet = x::Sheet::new(*name);
            sheet.cells.push(x::Cell {
                row: 0,
                column: 0,
                xf: 0,
                value: x::Value::Number(self.expected(source, i)),
                formula: Some(Box::new(x::Formula::parse("SecondAlias+1").unwrap())),
            });
            book.sheets.push(sheet);
        }
        // Select the exact source ordinal, including a global hidden by a
        // local on this sheet. The BIFF name and cell records keep their sizes.
        let raw = x::write(&book).unwrap().package.to_bytes().unwrap();
        let mut ole = litchi_cfb::OleFile::open(Cursor::new(raw), Default::default()).unwrap();
        let mut stream = ole.open_stream(&["Workbook"]).unwrap();
        let mut records = stream.as_mut_slice();
        let mut labels = 0;
        while records.len() >= 4 {
            let kind = u16::from_le_bytes(records[..2].try_into().unwrap());
            let len = u16::from_le_bytes(records[2..4].try_into().unwrap()) as usize;
            let (body, rest) = records[4..].split_at_mut(len);
            if kind == 0x18 {
                labels += 1;
                if labels == 3 {
                    let at = body.len() - 5;
                    assert_eq!(body[at] & 0x1f, 3);
                    body[at + 1..].copy_from_slice(&base.to_le_bytes());
                }
            }
            if kind == 6 {
                assert_eq!(body[22] & 0x1f, 3);
                body[23..27].copy_from_slice(&selected.to_le_bytes());
            }
            records = rest;
        }
        let mut out = litchi_cfb::writer::OleWriter::new();
        out.create_stream_owned(&["Workbook"], stream).unwrap();
        let mut bytes = Cursor::new(Vec::new());
        out.write_to(&mut bytes).unwrap();
        bytes.into_inner()
    }
}

// Declarations occupy column A in the evaluator. Wire ordinals or independently
// resolved textual names become direct references to those cells.
fn lexical(formula: &str, sheet: usize, declarations: &[(String, Option<usize>)]) -> String {
    let mut expr = text::parse(formula).unwrap();
    expr.walk_mut(&mut |node| {
        if let Expr::Name(name) = node {
            let at = match &name.scope {
                SheetScope::Local => declarations
                    .iter()
                    .position(|(s, i)| *i == Some(sheet) && s.eq_ignore_ascii_case(&name.name))
                    .or_else(|| {
                        declarations
                            .iter()
                            .position(|(s, i)| i.is_none() && s.eq_ignore_ascii_case(&name.name))
                    }),
                SheetScope::Sheet(s) => declarations.iter().position(|(n, i)| {
                    i.is_some_and(|i| TABS[i].eq_ignore_ascii_case(s))
                        && n.eq_ignore_ascii_case(&name.name)
                }),
                _ => None,
            }
            .expect("every published reference resolves");
            *node = Expr::Reference(Reference {
                scope: SheetScope::Local,
                target: Target::Cell(CellRef::new(at as u32, 0, true, true)),
            });
        }
    });
    text::print(&expr)
}

fn binary(tokens: &[u8], locals: &[bool]) -> String {
    let mut parsed = litchi_xlsb::formula::Parser::new(tokens, litchi_xlsb::raw::Limits::DEFAULT)
        .parse()
        .unwrap();
    for t in &mut parsed {
        if let Token::Name(i) = t {
            let ordinal = (*i - 1) as usize;
            assert!(
                !locals[ordinal],
                "XLSB PtgName selected a sheet-local declaration"
            );
            *t = Token::CellRef {
                row: ordinal as u32,
                col: 0,
                row_relative: false,
                col_relative: false,
            };
        }
    }
    litchi_xlsb::formula::Compiler::tokens_to_string(&parsed)
}

fn observed(bytes: &[u8], target: FileFormat) -> (Vec<String>, Vec<(String, bool)>) {
    if target == FileFormat::Xls {
        // Resolve the emitted BIFF8 ordinals through a different reader.
        // The lexical oracle below then evaluates the projected operands.
        return observed(&strict_export(bytes, FileFormat::Xlsx), FileFormat::Xlsx);
    }
    if target == FileFormat::Xlsx {
        let pkg = litchi_xlsx::Package::from_bytes(bytes).unwrap();
        let wb = pkg.workbook_ref();
        let names = wb.defined_names();
        let keys = names
            .iter()
            .map(|n| (n.name.clone(), n.local_sheet_id.map(|i| i as usize)))
            .collect::<Vec<_>>();
        let bodies = names
            .iter()
            .map(|n| lexical(&n.reference, n.local_sheet_id.unwrap_or(0) as usize, &keys))
            .collect();
        let cells = wb
            .sheets()
            .enumerate()
            .map(|(i, s)| {
                let (_, c) = s
                    .cells(s.stored_extent().unwrap().unwrap())
                    .unwrap()
                    .next()
                    .unwrap();
                match c {
                    litchi_xlsx::Cell::Formula(f) => (lexical(f.text(), i, &keys), true),
                    litchi_xlsx::Cell::Value(litchi_xlsx::Value::Number(n)) => {
                        (n.as_f64().unwrap().to_string(), false)
                    },
                    other => panic!("unexpected cell {other:?}"),
                }
            })
            .collect();
        return (bodies, cells);
    }
    let pkg = litchi_xlsb::Package::from_bytes(bytes).unwrap();
    let wb = pkg.workbook().unwrap();
    let part = pkg.opc_package().main_document_part().unwrap();
    let limits = litchi_xlsb::raw::Limits::DEFAULT;
    let defs = litchi_xlsb::raw::Records::new(part.blob(), limits)
        .map(Result::unwrap)
        .filter(|r| r.kind() == litchi_xlsb::raw::kind::NAME)
        .map(|r| litchi_xlsb::named_ranges::Definition::parse(r.payload(), limits).unwrap())
        .collect::<Vec<_>>();
    let locals = defs
        .iter()
        .map(|n| n.sheet_id.is_some())
        .collect::<Vec<_>>();
    let bodies = defs
        .iter()
        .map(|n| binary(n.formula.as_ref().unwrap(), &locals))
        .collect();
    let cells = (0..2)
        .map(|i| {
            let sheet = wb.worksheet(i).unwrap();
            let cell = sheet.get_cell(0, 0).unwrap();
            if let Some(tokens) = cell.formula_bytes() {
                (binary(tokens, &locals), true)
            } else {
                (number(cell.value()).to_string(), false)
            }
        })
        .collect();
    (bodies, cells)
}

// Use an in-memory sheet so the evaluator cannot satisfy an assertion from
// a serialized formula cache.
#[derive(Debug)]
struct Evaluation {
    sheet: litchi_xlsb::sheet::Worksheet,
    names: [String; 1],
}
type EvalResult<T> = litchi_xlsb::package::error::Result<T>;
impl litchi_core::sheet::WorkbookTrait for Evaluation {
    type Error = litchi_xlsb::package::error::Error;
    type Worksheet<'a> = &'a litchi_xlsb::sheet::Worksheet;
    type Worksheets<'a> = std::iter::Once<EvalResult<Self::Worksheet<'a>>>;
    fn active_sheet_index(&self) -> usize {
        0
    }
    fn active_worksheet(&self) -> EvalResult<Self::Worksheet<'_>> {
        Ok(&self.sheet)
    }
    fn worksheet_by_index(&self, _: usize) -> EvalResult<Self::Worksheet<'_>> {
        Ok(&self.sheet)
    }
    fn worksheet_by_name(&self, _: &str) -> EvalResult<Self::Worksheet<'_>> {
        Ok(&self.sheet)
    }
    fn worksheet_count(&self) -> usize {
        1
    }
    fn worksheet_names(&self) -> &[String] {
        &self.names
    }
    fn worksheets(&self) -> Self::Worksheets<'_> {
        std::iter::once(Ok(&self.sheet))
    }
}

#[tokio::test]
async fn recalculation_or_cell_loss_across_excel_name_scopes() {
    for (source, target) in [
        (FileFormat::Xls, FileFormat::Xlsx),
        (FileFormat::Xls, FileFormat::Xlsb),
        (FileFormat::Xlsx, FileFormat::Xlsb),
        (FileFormat::Xlsb, FileFormat::Xlsx),
        (FileFormat::Xlsx, FileFormat::Xls),
        (FileFormat::Xlsb, FileFormat::Xls),
    ] {
        for shadow in 0..2 {
            for builtin in [false, true] {
                for local in [false, true] {
                    for nested in [false, true] {
                        let case = Case {
                            shadow,
                            builtin,
                            local,
                            nested,
                        };
                        let input = if source == FileFormat::Xlsx {
                            case.xlsx()
                        } else {
                            case.native(source)
                        };
                        let strict = convert(&input, target, &Options::new().on_loss(OnLoss::Fail));
                        let strict_ok = strict.is_ok();
                        if source == FileFormat::Xlsb && local {
                            assert!(!strict_ok, "a sheet-local BrtName operand is not portable");
                        } else if (source == FileFormat::Xls && !local)
                            || target == FileFormat::Xlsx
                            || (source == FileFormat::Xlsx && shadow == 1 && !local && nested)
                        {
                            assert!(
                                strict_ok,
                                "a representable {source:?}->{target:?} binding was refused: {case:?}"
                            );
                        }
                        let converted = match strict {
                            Ok(ok) => ok,
                            Err(Error::LossRefused { .. }) => {
                                convert(&input, target, &Options::new()).unwrap()
                            },
                            Err(e) => panic!("{case:?}: {e}"),
                        };
                        let (names, cells) = observed(&converted.output, target);
                        let mut scratch = litchi_xlsb::sheet::Worksheet::new("Evaluation".into());
                        for (row, body) in
                            names.iter().chain(cells.iter().map(|(s, _)| s)).enumerate()
                        {
                            scratch.add_cell(litchi_xlsb::package::Cell::new(
                                row as u32,
                                0,
                                CellValue::Formula {
                                    formula: body.clone(),
                                    cached_value: None,
                                    is_array: false,
                                    array_range: None,
                                },
                            ));
                        }
                        let eval_book = Evaluation {
                            sheet: scratch,
                            names: ["Evaluation".into()],
                        };
                        let evaluator = litchi_eval::FormulaEvaluator::new(&eval_book);
                        for (i, (_, live)) in cells.iter().enumerate() {
                            let v = evaluator
                                .evaluate_cell("Evaluation", (names.len() + i + 1) as u32, 1)
                                .await
                                .unwrap();
                            assert_eq!(
                                number(&v).to_string(),
                                case.expected(source, i).to_string(),
                                "{source:?}->{target:?} {case:?} sheet {i}"
                            );
                            if !live {
                                assert!(
                                    !strict_ok
                                        && converted.report.findings().iter().any(|f| f.category
                                            == Category::Formulas
                                            && f.location
                                                == Location::Cell {
                                                    sheet: i,
                                                    row: 0,
                                                    column: 0
                                                }),
                                    "{case:?}"
                                );
                            }
                        }
                    }
                }
            }
        }
    }
}

#[test]
fn rule_operands_and_print_titles_follow_the_compiled_name_scope() {
    use litchi_xlsx::authoring as x;
    for (shadow, relative) in [(0, false), (1, false), (1, true)] {
        let mut book = x::Workbook::default();
        for (scope, value) in [
            (x::NameScope::Workbook, "13"),
            (x::NameScope::Sheet(shadow), "6"),
        ] {
            book.names.push(x::DefinedName {
                name: "MarginFactor".into(),
                scope,
                builtin: None,
                hidden: false,
                function: false,
                comment: None,
                formula: Some(text::parse(value).unwrap()),
            });
        }
        book.names.push(x::DefinedName {
            name: "Print_Titles".into(),
            scope: x::NameScope::Sheet(0),
            builtin: Some(x::BuiltinName::PrintTitles),
            hidden: false,
            function: false,
            comment: None,
            formula: Some(text::parse("East!$1:$2").unwrap()),
        });
        let mut east = x::Sheet::new("East");
        let ranges = vec![x::Range::new(5, 3, 6, 3)];
        east.validations.push(x::Validation {
            ranges: ranges.clone(),
            kind: x::DvKind::Whole,
            operator: x::CompareOp::Between,
            formula1: Some(
                text::parse(if relative {
                    "C5+MarginFactor"
                } else {
                    "$C$5+MarginFactor"
                })
                .unwrap(),
            ),
            formula2: Some(
                text::parse(if relative {
                    "$B6+MarginFactor"
                } else {
                    "$B$6+MarginFactor"
                })
                .unwrap(),
            ),
            ..Default::default()
        });
        east.conditional_formats.push(x::ConditionalFormat {
            ranges,
            rule: x::CfRule::Expression(text::parse("C5>MarginFactor").unwrap()),
            style: Default::default(),
            stop_if_true: true,
        });
        book.sheets = vec![east, x::Sheet::new("West")];
        let input = x::write(&book, &x::Options::default()).unwrap();
        let strict = Options::new().on_loss(OnLoss::Fail);
        let result = convert(&input, FileFormat::Xlsb, &strict);
        if shadow == 0 {
            assert!(matches!(result, Err(Error::LossRefused { .. })));
            let permissive = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
            for category in [Category::DataValidation, Category::ConditionalFormatting] {
                assert!(
                    permissive
                        .report
                        .findings()
                        .iter()
                        .any(|f| f.category == category)
                );
            }
            continue;
        }
        let binary = if relative {
            assert!(matches!(result, Err(Error::LossRefused { .. })));
            let warned = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
            assert!(
                warned
                    .report
                    .findings()
                    .iter()
                    .any(|f| f.reason == litchi_convert::Reason::XlsbValidationOrigin
                        && f.location == Location::SheetObject { sheet: 0, index: 0 })
            );
            assert!(matches!(
                convert(&warned.output, FileFormat::Xlsx, &strict),
                Err(Error::LossRefused { .. })
            ));
            warned
        } else {
            result.unwrap()
        };
        let pkg = litchi_xlsb::Package::from_bytes(&binary.output).unwrap();
        let wb = pkg.workbook().unwrap();
        let names = wb.defined_name_entries().unwrap();
        assert!(
            names
                .iter()
                .any(|n| n.built_in && n.name == "Print_Titles" && n.scope == Some(0))
        );
        let sheet = wb.worksheet(0).unwrap();
        for expr in [
            &sheet.data_validations()[0]
                .formula1_binary
                .as_ref()
                .unwrap()
                .rgce,
            &sheet.data_validations()[0]
                .formula2_binary
                .as_ref()
                .unwrap()
                .rgce,
            &sheet.conditional_formattings()[0].rules[0].formulas[0],
        ] {
            let tokens = litchi_xlsb::formula::Parser::with_base_cell_and_extra(
                expr,
                &[],
                5,
                3,
                litchi_xlsb::raw::Limits::DEFAULT,
            )
            .parse()
            .unwrap();
            assert!(tokens.contains(&Token::Name(1)));
        }
        let options = if relative { Options::new() } else { strict };
        let xml = convert(&binary.output, FileFormat::Xlsx, &options).unwrap();
        let pkg = litchi_xlsx::Package::from_bytes(&xml.output).unwrap();
        let sheet = pkg.workbook_ref().sheet("East").unwrap().unwrap();
        let dv = sheet.data_validations().unwrap();
        let cf = sheet.conditional_formattings().unwrap();
        let f1 = dv[0].validations()[0].formula1().unwrap();
        assert!(
            matches!(f1,litchi_xlsx::data_validation::ListSource::Formula(f) if f.as_str().contains(if relative { "C5" } else { "$C$5" })&&f.as_str().contains("_Workbook_Name"))
        );
        let f2 = dv[0].validations()[0].formula2().unwrap().as_str();
        assert!(
            f2.contains(if relative { "$B6" } else { "$B$6" }) && f2.contains("_Workbook_Name")
        );
        assert!(cf[0].rules[0].formulas[0].contains("_Workbook_Name"));
        assert!(
            pkg.workbook_ref()
                .defined_names()
                .iter()
                .any(|n| n.local_sheet_id == Some(0) && n.name == "_xlnm.Print_Titles")
        );
    }
}

#[test]
fn group_formulas_resolve_the_original_brtname_ordinal() {
    use litchi_xlsb::{
        formula::{Group, GroupKind, Range},
        named_ranges::Definition,
    };
    for kind in [GroupKind::Array, GroupKind::Shared] {
        let mut book = Builder::new();
        for (scope, value) in [(None, 13), (Some(0), 6)] {
            book.add_named_range(
                Definition::new("MarginFactor".into(), scope).with_formula(vec![0x1e, value, 0]),
            );
        }
        let mut east = Worksheet::new("East");
        for row in 0..2 {
            east.set_cell(row, 0, CellValue::Float(13.));
        }
        east.set_formula_group_binary(Group {
            kind,
            range: Range::new(0, 1, 0, 0).unwrap(),
            always_calculate: true,
            unused_flags: 0,
            formula: ParsedFormula {
                rgce: vec![0x43, 1, 0, 0, 0],
                rgcb: vec![],
            },
        })
        .unwrap();
        book.add_worksheet(east);
        book.add_worksheet(Worksheet::new("West"));
        let source = book.build().unwrap().to_bytes().unwrap();
        let out = convert(
            &source,
            FileFormat::Xlsx,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
        let pkg = litchi_xlsx::Package::from_bytes(&out.output).unwrap();
        let sheet = pkg.workbook_ref().sheet("East").unwrap().unwrap();
        let mut formulas = 0;
        for (_, cell) in sheet
            .cells(sheet.stored_extent().unwrap().unwrap())
            .unwrap()
        {
            if let litchi_xlsx::Cell::Formula(f) = cell {
                assert_eq!(f.text(), "West!_Workbook_Name1");
                formulas += 1;
            }
        }
        assert_eq!(formulas, if kind == GroupKind::Array { 1 } else { 2 });
    }
}

use litchi_xlsx::authoring as xml;

fn declaration(spelling: &str, scope: xml::NameScope, formula: &str) -> xml::DefinedName {
    xml::DefinedName {
        name: spelling.into(),
        scope,
        builtin: None,
        hidden: false,
        function: false,
        comment: None,
        formula: Some(text::parse(formula).unwrap()),
    }
}

fn operand_cell(column: u32, formula: &str, cached: f64) -> xml::Cell {
    xml::Cell {
        row: 0,
        column,
        xf: 0,
        value: xml::Value::Number(cached),
        formula: Some(Box::new(xml::Formula {
            expr: text::parse(formula).unwrap(),
            kind: xml::FormulaKind::Normal,
        })),
    }
}

fn xlsx_bytes(book: &xml::Workbook) -> Vec<u8> {
    xml::write(book, &xml::Options::default()).unwrap()
}

fn strict_export(input: &[u8], target: FileFormat) -> Vec<u8> {
    convert(input, target, &Options::new().on_loss(OnLoss::Fail))
        .unwrap()
        .output
}

fn biff_name_operands(input: &[u8]) -> Vec<u32> {
    let mut ole = litchi_cfb::OleFile::open(Cursor::new(input), Default::default()).unwrap();
    let stream = ole.open_stream(&["Workbook"]).unwrap();
    let mut rest = stream.as_slice();
    let mut operands = Vec::new();
    while rest.len() >= 4 {
        let kind = u16::from_le_bytes(rest[..2].try_into().unwrap());
        let length = u16::from_le_bytes(rest[2..4].try_into().unwrap()) as usize;
        let payload = &rest[4..4 + length];
        if kind == 6 {
            // These scalar formulas all start with a PtgName.
            assert_eq!(payload[22] & 0x1f, 3);
            operands.push(u32::from_le_bytes(payload[23..27].try_into().unwrap()));
        }
        rest = &rest[4 + length..];
    }
    operands
}

#[test]
fn xls_export_disambiguates_user_and_builtin_names_before_scope_fallback() {
    for builtin in [
        xml::BuiltinName::Criteria,
        xml::BuiltinName::Extract,
        xml::BuiltinName::FilterDatabase,
        xml::BuiltinName::PrintArea,
        xml::BuiltinName::PrintTitles,
    ] {
        for shadow in 0..2 {
            let bare = builtin.name();
            let mut book = xml::Workbook::default();
            book.names.push(declaration(
                bare,
                xml::NameScope::Workbook,
                "East!$C$1:$C$3",
            ));
            let mut local = declaration(bare, xml::NameScope::Sheet(shadow), "East!$C$1:$C$8");
            local.builtin = Some(builtin);
            book.names.push(local);
            for (index, name) in TABS.iter().enumerate() {
                let mut sheet = xml::Sheet::new(*name);
                sheet
                    .cells
                    .push(operand_cell(0, &format!("ROWS({bare})"), 3.));
                if index == shadow {
                    sheet
                        .cells
                        .push(operand_cell(1, &format!("ROWS(_xlnm.{bare})"), 8.));
                }
                book.sheets.push(sheet);
            }
            let bytes = strict_export(&xlsx_bytes(&book), FileFormat::Xls);
            let expected = if shadow == 0 { [1, 2, 1] } else { [1, 1, 2] };
            assert_eq!(
                biff_name_operands(&bytes),
                expected,
                "{builtin:?} on tab {shadow}"
            );
        }
    }
}

#[test]
fn xls_workbook_aliases_select_the_first_sheet_but_binary_ordinals_are_explicit() {
    for builtin in [false, true] {
        for shadow in 0..2 {
            let case = Case {
                shadow,
                builtin,
                local: false,
                nested: true,
            };
            for source in [FileFormat::Xlsx, FileFormat::Xlsb] {
                let input = if source == FileFormat::Xlsx {
                    case.xlsx()
                } else {
                    case.native(source)
                };
                let bytes = strict_export(&input, FileFormat::Xls);
                let pkg = litchi_xls::Package::from_bytes(&bytes).unwrap();
                let defs = pkg.reader_ref().unwrap().defined_name_records();
                let alias = defs.iter().find(|n| n.name == "FirstAlias").unwrap();
                let expected = if source == FileFormat::Xlsx && shadow == 0 {
                    2
                } else {
                    1
                };
                assert_eq!(alias.formula_tokens[0] & 0x1f, 3);
                assert_eq!(alias.formula_tokens[1], expected, "{source:?} {case:?}");
            }
        }
    }
}

fn add_rules(sheet: &mut xml::Sheet, operand: &str) {
    let ranges = vec![xml::Range::new(3, 3, 3, 3)];
    sheet.validations.push(xml::Validation {
        ranges: ranges.clone(),
        kind: xml::DvKind::Whole,
        operator: xml::CompareOp::Between,
        formula1: Some(text::parse(operand).unwrap()),
        formula2: Some(text::parse(&format!("{operand}+8")).unwrap()),
        ..Default::default()
    });
    sheet.conditional_formats.push(xml::ConditionalFormat {
        ranges,
        rule: xml::CfRule::Expression(text::parse(&format!("{operand}>1")).unwrap()),
        style: Default::default(),
        stop_if_true: true,
    });
}

#[test]
fn hidden_filter_references_use_a_live_ordinary_range() {
    let mut book = xml::Workbook::default();
    let mut name = declaration(
        "_FilterDatabase",
        xml::NameScope::Sheet(0),
        "East!$A$3:$B$5",
    );
    name.builtin = Some(xml::BuiltinName::FilterDatabase);
    name.hidden = true;
    book.names.push(name);
    let mut sheet = xml::Sheet::new("East");
    let operand = "ROWS(_xlnm._FilterDatabase)";
    sheet.cells.push(operand_cell(0, operand, 3.));
    add_rules(&mut sheet, operand);
    book.sheets.push(sheet);
    let xls = strict_export(&xlsx_bytes(&book), FileFormat::Xls);
    let output = strict_export(&xls, FileFormat::Xlsx);
    let pkg = litchi_xlsx::Package::from_bytes(&output).unwrap();
    let wb = pkg.workbook_ref();
    let names = wb.defined_names();
    let original = names
        .iter()
        .find(|n| n.name == "_xlnm._FilterDatabase")
        .unwrap();
    let alias = names
        .iter()
        .find(|n| n.name != original.name && n.hidden && n.reference == original.reference)
        .unwrap();
    let part = litchi_opc::OpcPackage::from_bytes(&output, Default::default()).unwrap();
    let sheet = part
        .get_part(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let body = std::str::from_utf8(sheet.blob()).unwrap();
    assert_eq!(body.matches(&alias.name).count(), 4, "{body}");
    // A workbook-scoped BrtName can be referenced by index on either tab.
    book.names[0].scope = xml::NameScope::Workbook;
    let binary = strict_export(&xlsx_bytes(&book), FileFormat::Xlsb);
    let output = strict_export(&binary, FileFormat::Xlsx);
    let pkg = litchi_xlsx::Package::from_bytes(&output).unwrap();
    let names = pkg.workbook_ref().defined_names();
    let live = names
        .iter()
        .find(|n| n.hidden && n.name != "_xlnm._FilterDatabase")
        .unwrap();
    let sheet = pkg.workbook_ref().sheets().next().unwrap();
    let cell = sheet
        .cells(sheet.stored_extent().unwrap().unwrap())
        .unwrap()
        .next()
        .unwrap()
        .1;
    assert!(matches!(cell,litchi_xlsx::Cell::Formula(f) if f.text().contains(&live.name)));
}

fn edit_part(bytes: &[u8], path: &str, change: impl FnOnce(&mut Vec<u8>)) -> Vec<u8> {
    let mut package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new(path).unwrap();
    let mut data = package.get_part(&uri).unwrap().blob().to_vec();
    change(&mut data);
    package.replace_part_payloads(vec![(uri, data)]).unwrap();
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    output
}

fn assert_unavailable_consumers(bytes: &[u8], target: FileFormat) {
    assert!(matches!(
        convert(bytes, target, &Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused { .. })
    ));
    let output = convert(bytes, target, &Options::new()).unwrap();
    let findings = output.report.findings();
    for column in 0..2 {
        assert!(
            findings.iter().any(|f| f.category == Category::Formulas
                && f.location
                    == Location::Cell {
                        sheet: 0,
                        row: 0,
                        column
                    }),
            "{findings:?}"
        );
    }
    for category in [
        Category::DataValidation,
        Category::ConditionalFormatting,
        Category::DefinedNames,
    ] {
        assert!(
            findings.iter().any(|f| f.category == category),
            "{findings:?}"
        );
    }
    if target == FileFormat::Xls {
        let pkg = litchi_xls::Package::from_bytes(&output.output).unwrap();
        let sheet = pkg.reader_ref().unwrap().xls_worksheet(0).unwrap();
        for (column, value) in [(0, 37.), (1, 41.)] {
            assert_eq!(number(sheet.get_cell(0, column).unwrap().value()), value);
        }
    }
}

fn alias_book(operand: &str) -> xml::Workbook {
    let mut book = xml::Workbook::default();
    book.names
        .push(declaration("Price", xml::NameScope::Workbook, operand));
    book.names.push(declaration(
        "TotalPrice",
        xml::NameScope::Workbook,
        "Price+4",
    ));
    let mut sheet = xml::Sheet::new("East");
    sheet.cells.push(operand_cell(0, "Price", 37.));
    sheet.cells.push(operand_cell(1, "TotalPrice", 41.));
    add_rules(&mut sheet, "TotalPrice");
    book.sheets.push(sheet);
    book
}

#[test]
fn external_names_and_cells_propagate_through_aliases_to_caches_and_rules() {
    for operand in ["'[1]Data'!$C$1", "[1]!Outside"] {
        let mut book = alias_book(operand);
        book.external_books.push(xml::ExternalBook {
            target: "source-data.xlsx".into(),
            sheets: vec!["Data".into()],
            names: vec!["Outside".into()],
        });
        let input = edit_part(
            &xlsx_bytes(&book),
            "/xl/externalLinks/externalLink1.xml",
            |bytes| {
                let source = String::from_utf8(std::mem::take(bytes)).unwrap();
                *bytes=source.replace("name=\"Outside\"/>","name=\"Outside\" refersTo=\"Data!$C$1\"/>")
             .replace("</externalBook>",r#"<sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="C1" t="n"><v>37</v></cell></row></sheetData></sheetDataSet></externalBook>"#).into_bytes();
            },
        );
        let bytes = strict_export(&input, FileFormat::Xls);
        let pkg = litchi_xls::Package::from_bytes(&bytes).unwrap();
        let links = pkg.reader_ref().unwrap().external_links();
        let sheet = &links.external_workbooks().next().unwrap().sheets()[0];
        assert_eq!(
            sheet.cache_rows()[0].values(),
            &[litchi_xls::CachedValue::Number(37.)]
        );
        let litchi_xls::NameBody::ExternalDefinedName { formula_bytes, .. } =
            links.external_names()[0].body()
        else {
            panic!()
        };
        assert_eq!(formula_bytes, &[0x3a, 0, 0, 0, 0, 0, 0, 2, 0]);
        let back = strict_export(&bytes, FileFormat::Xlsx);
        let restored = litchi_xlsx::Package::from_bytes(&back).unwrap();
        let mut links = restored.edit_external_links().unwrap();
        let entries = links.entries().unwrap();
        let litchi_xlsx::external_links::Link::Workbook(link) = &entries[0].link else {
            panic!()
        };
        assert_eq!(
            link.defined_names[0].refers_to.as_deref(),
            Some("Data!$C$1")
        );
        assert_eq!(
            link.cached_sheets[0].rows[0].cells[0].raw_value.as_deref(),
            Some("37")
        );
        assert_unavailable_consumers(&input, FileFormat::Xlsb);
        assert_unavailable_consumers(&xlsx_bytes(&book), FileFormat::Xls);
    }
}

#[test]
fn dependency_checks_follow_workbook_alias_scope_and_worksheet_rule_operands() {
    for builtin in [false, true] {
        let case = Case {
            shadow: 0,
            builtin,
            local: false,
            nested: true,
        };
        let pkg = litchi_xlsx::Package::from_bytes(&case.xlsx()).unwrap();
        let wb = pkg.workbook_ref();
        assert_eq!(
            wb.defined_name_dependency(1).unwrap().as_deref(),
            Some("/namedrange[3]")
        );
        assert!(wb.defined_name_dependency(0).unwrap().is_none());
    }
    for surface in ["cf", "validation"] {
        let mut book = xml::Workbook::default();
        book.names
            .push(declaration("Rate", xml::NameScope::Workbook, "13"));
        let mut sheet = xml::Sheet::new("East");
        add_rules(&mut sheet, "Rate");
        if surface == "cf" {
            sheet.validations.clear();
        } else {
            sheet.conditional_formats.clear();
            sheet.validations[0].formula1 = Some(Expr::Number(2.));
        }
        book.sheets.push(sheet);
        let pkg = litchi_xlsx::Package::from_bytes(&xlsx_bytes(&book)).unwrap();
        let dep = pkg.workbook_ref().defined_name_dependency(0).unwrap();
        assert_eq!(dep, Some(format!("/sheet[1]/{surface}[1]")));
    }
}

#[test]
fn macro_and_function_declarations_cannot_become_ordinary_values() {
    let book = alias_book("37");
    let input = xlsx_bytes(&book);
    for flags in ["function=\"1\"", "vbProcedure=\"1\"", "xlm=\"1\""] {
        let data = edit_part(&input, "/xl/workbook.xml", |bytes| {
            let source = String::from_utf8(std::mem::take(bytes)).unwrap();
            *bytes = source
                .replace("name=\"Price\"", &format!("name=\"Price\" {flags}"))
                .into_bytes();
        });
        for target in [FileFormat::Xlsb, FileFormat::Xls] {
            assert_unavailable_consumers(&data, target);
        }
    }
    let binary = strict_export(&input, FileFormat::Xlsb);
    for flags in [8, 10, 12, 14] {
        let source = edit_part(&binary, "/xl/workbook.bin", |bytes| {
            use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
            let original = std::mem::take(bytes);
            let mut writer = Encoder::new(bytes, Limits::DEFAULT);
            let mut changed = false;
            for record in Records::new(&original, Limits::DEFAULT).map(Result::unwrap) {
                if !changed && record.kind() == kind::NAME {
                    let mut payload = record.payload().to_vec();
                    payload[0] |= flags;
                    if flags & 2 == 0 {
                        payload[4] = b'P';
                    }
                    // Four additional nullable strings follow a macro declaration.
                    payload.extend([0xff; 16]);
                    writer.write_record(record.kind(), &payload).unwrap();
                    changed = true;
                } else {
                    writer
                        .write_record(record.kind(), record.payload())
                        .unwrap();
                }
            }
        });
        assert_unavailable_consumers(&source, FileFormat::Xlsx);
    }
}

#[test]
fn rule_priorities_override_xml_order_across_groups() {
    let mut book = xml::Workbook::default();
    let mut sheet = xml::Sheet::new("East");
    for (col, value) in [(3, 1), (4, 2), (3, 3)] {
        sheet.conditional_formats.push(xml::ConditionalFormat {
            ranges: vec![xml::Range::new(3, col, 3, col)],
            rule: xml::CfRule::Expression(text::parse(&format!("A1>{value}")).unwrap()),
            style: Default::default(),
            stop_if_true: true,
        });
    }
    book.sheets.push(sheet);
    let input = edit_part(&xlsx_bytes(&book), "/xl/worksheets/sheet1.xml", |bytes| {
        let s = String::from_utf8(std::mem::take(bytes)).unwrap();
        *bytes = s.replace("priority=\"1\"", "priority=\"4\"").into_bytes();
    });
    let binary = strict_export(&input, FileFormat::Xlsb);
    let pkg = litchi_xlsb::Package::from_bytes(&binary).unwrap();
    let wb = pkg.workbook().unwrap();
    let sheet = wb.worksheet(0).unwrap();
    let mut rules = sheet
        .conditional_formattings()
        .iter()
        .flat_map(|g| &g.rules)
        .collect::<Vec<_>>();
    rules.sort_by_key(|r| r.priority);
    let order = rules
        .iter()
        .map(|r| r.formula_texts[0].clone())
        .collect::<Vec<_>>();
    assert_eq!(order, ["(A1>2)", "(A1>3)", "(A1>1)"]);
    let back = strict_export(&binary, FileFormat::Xlsx);
    let pkg = litchi_xlsx::Package::from_bytes(&back).unwrap();
    let mut rules = pkg
        .workbook_ref()
        .sheets()
        .next()
        .unwrap()
        .conditional_formattings()
        .unwrap()
        .into_iter()
        .flat_map(|g| g.rules)
        .collect::<Vec<_>>();
    rules.sort_by_key(|r| r.priority);
    assert_eq!(
        rules
            .iter()
            .map(|r| r.formulas[0].clone())
            .collect::<Vec<_>>(),
        order
    );
    assert!(rules.iter().all(|r| r.stop_if_true));
}

#[test]
fn binary_defined_name_comments_roundtrip_with_scope_and_builtin_identity() {
    let mut book = alias_book("37");
    let comment = "Tax factor €";
    book.names[0].comment = Some(comment.into());
    let mut builtin = declaration("Print_Titles", xml::NameScope::Sheet(0), "East!$1:$2");
    builtin.builtin = Some(xml::BuiltinName::PrintTitles);
    builtin.comment = Some("Header rows".into());
    book.names.push(builtin);
    let binary = strict_export(&xlsx_bytes(&book), FileFormat::Xlsb);
    let pkg = litchi_xlsb::Package::from_bytes(&binary).unwrap();
    let defs = pkg.workbook().unwrap().defined_name_entries().unwrap();
    assert_eq!(defs[0].comment.as_deref(), Some(comment));
    assert_eq!(defs[2].comment.as_deref(), Some("Header rows"));
    assert!(defs[2].built_in);
    let back = strict_export(&binary, FileFormat::Xlsx);
    let pkg = litchi_xlsx::Package::from_bytes(&back).unwrap();
    let defs = pkg.workbook_ref().defined_names();
    assert_eq!(defs[0].comment.as_deref(), Some(comment));
    assert_eq!(defs[2].comment.as_deref(), Some("Header rows"));
}

#[test]
fn forward_sheet_aliases_use_indexed_biff_names_at_every_depth() {
    for depth in [0, 1, 3] {
        for tab in [0, 1] {
            let mut book = alias_book("37");
            book.sheets.push(xml::Sheet::new("West"));
            let local = TABS[tab];
            for i in 0..=depth {
                let target = if i == depth {
                    format!("{local}!UnitCost+1")
                } else {
                    format!("CostAlias{}", i + 1)
                };
                if i == 0 {
                    book.names[0].formula = Some(text::parse(&target).unwrap());
                } else {
                    book.names.push(declaration(
                        &format!("CostAlias{i}"),
                        xml::NameScope::Workbook,
                        &target,
                    ));
                }
            }
            book.names
                .push(declaration("UnitCost", xml::NameScope::Sheet(tab), "36"));
            let bytes = strict_export(&xlsx_bytes(&book), FileFormat::Xls);
            let pkg = litchi_xls::Package::from_bytes(&bytes).unwrap();
            let names = pkg.reader_ref().unwrap().defined_name_records();
            let owner = &names[if depth == 0 { 0 } else { depth + 1 }];
            let operand = &owner.formula_tokens;
            assert_eq!(operand[0] & 0x1f, 3, "a forward local alias needs PtgName");
            assert_eq!(usize::from(operand[1]), names.len());
        }
    }
}

#[test]
fn binary_name_comment_control_characters_survive_xml_normalization() {
    let input = edit_part(
        &xlsx_bytes(&alias_book("37")),
        "/xl/workbook.xml",
        |bytes| {
            let raw = String::from_utf8(std::mem::take(bytes)).unwrap();
            *bytes = raw
                .replace(
                    "name=\"Price\"",
                    r#"name="Price" comment="A&#10;B&#9;C&#13;D""#,
                )
                .into_bytes();
        },
    );
    let out = strict_export(&strict_export(&input, FileFormat::Xlsb), FileFormat::Xlsx);
    let pkg = litchi_xlsx::Package::from_bytes(&out).unwrap();
    assert_eq!(
        pkg.workbook_ref().defined_names()[0].comment.as_deref(),
        Some("A\nB\tC\rD")
    );
}

fn transfer_source(names: &[(&str, u8, u8)], root: u8) -> litchi_xlsb::Package {
    use litchi_xlsb::named_ranges::Definition;
    let mut builder = Builder::new();
    for &(name, tag, value) in names {
        let code = if tag == 0x23 {
            vec![tag, value, 0, 0, 0]
        } else {
            vec![0x1e, value, 0]
        };
        let d = Definition::new(name.into(), None).with_formula(code);
        if tag == 0x20 {
            builder.add_builtin_named_range(d);
        } else {
            builder.add_named_range(d);
        }
    }
    let mut sheet = Worksheet::new("Data");
    sheet.set_cell_formula_binary(
        0,
        0,
        CellValue::Float(13.),
        ParsedFormula {
            rgce: vec![0x43, root, 0, 0, 0],
            rgcb: vec![],
        },
        false,
        0,
    );
    builder.add_worksheet(sheet);
    builder.build().unwrap()
}

fn transfer_name(source: &litchi_xlsb::Package, target: &litchi_xlsb::Package, allowed: bool) {
    use litchi_xlsb::cell_values::Reference;
    let mut edit = target.edit().unwrap();
    let result = edit.transfer_cell(
        source.workbook().unwrap(),
        0,
        Reference::new(0, 0).unwrap(),
        0,
        Reference::new(2, 0).unwrap(),
    );
    assert_eq!(result.is_ok(), allowed, "{result:?}");
    let output = edit.commit().unwrap().into_package();
    let wb = output.workbook().unwrap();
    let grid = wb.worksheet(0).unwrap();
    assert_eq!(grid.get_cell(2, 0).is_some(), allowed);
}

#[test]
fn transfer_follows_names_by_identity_instead_of_raw_operand_bytes() {
    let donor = transfer_source(&[("BaseCost", 0, 13), ("InvoiceTotal", 0x23, 1)], 2);
    for (index, allowed) in [(1, false), (3, true)] {
        let target = transfer_source(
            &[
                ("Shipping", 0, 29),
                ("InvoiceTotal", 0x23, index),
                ("BaseCost", 0, 13),
            ],
            2,
        );
        transfer_name(&donor, &target, allowed);
    }
    let changed = transfer_source(&[("BaseCost", 0, 29), ("InvoiceTotal", 0x23, 1)], 2);
    transfer_name(&donor, &changed, false);
}

#[test]
fn transfer_distinguishes_builtin_and_procedure_kinds() {
    let ordinary = transfer_source(&[("Criteria", 0, 13)], 1);
    let builtin = transfer_source(&[("Criteria", 0x20, 13)], 1);
    transfer_name(&ordinary, &builtin, false);
    transfer_name(&builtin, &ordinary, false);
    let procedure = |kind: u8| {
        let body = edit_part(&ordinary.to_bytes().unwrap(), "/xl/workbook.bin", |bytes| {
            use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
            let old = std::mem::take(bytes);
            let mut writer = Encoder::new(bytes, Limits::DEFAULT);
            for record in Records::new(&old, Limits::DEFAULT).map(Result::unwrap) {
                let mut payload = record.payload().to_vec();
                if record.kind() == kind::NAME {
                    payload[0] = kind;
                    payload[4] = b'X';
                    payload.extend([0xff; 16]);
                }
                writer.write_record(record.kind(), &payload).unwrap();
            }
        });
        litchi_xlsb::Package::from_bytes(&body).unwrap()
    };
    transfer_name(&procedure(8), &procedure(12), false);
}

#[test]
fn transfer_detects_reordered_and_divergent_cycles() {
    let source = transfer_source(&[("LeftRate", 0x23, 2), ("RightRate", 0x23, 1)], 1);
    let equivalent = transfer_source(&[("RightRate", 0x23, 2), ("LeftRate", 0x23, 1)], 2);
    let broken = transfer_source(&[("LeftRate", 0x23, 2), ("RightRate", 0x23, 2)], 1);
    transfer_name(&source, &equivalent, true);
    transfer_name(&source, &broken, false);
}

#[test]
fn native_calls_do_not_bind_to_same_spelled_function_declarations() {
    for function in ["SUM", "MIN", "AVERAGE"] {
        let mut book = xml::Workbook::default();
        let mut name = declaration(function, xml::NameScope::Workbook, "89");
        name.function = true;
        book.names.push(name);
        let mut sheet = xml::Sheet::new("East");
        let formula = format!("{function}($C$1:$C$1)");
        sheet.cells.push(operand_cell(0, &formula, 3.));
        sheet.cells.push(xml::Cell {
            row: 0,
            column: 2,
            xf: 0,
            value: xml::Value::Number(3.),
            formula: None,
        });
        add_rules(&mut sheet, &formula);
        book.sheets.push(sheet);
        let bytes = xlsx_bytes(&book);
        for target in [FileFormat::Xls, FileFormat::Xlsb] {
            let result = convert(&bytes, target, &Options::new()).unwrap();
            assert!(
                result
                    .report
                    .findings()
                    .iter()
                    .all(|f| f.category == Category::DefinedNames),
                "{:?}",
                result.report.findings()
            );
            let back = convert(&result.output, FileFormat::Xlsx, &Options::new()).unwrap();
            let part =
                litchi_opc::OpcPackage::from_bytes(&back.output, Default::default()).unwrap();
            let xml = std::str::from_utf8(
                part.get_part(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
                    .unwrap()
                    .blob(),
            )
            .unwrap();
            assert_eq!(xml.matches(&format!("{function}(")).count(), 4, "{xml}");
        }
        let pkg = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
        assert!(
            pkg.workbook_ref()
                .defined_name_dependency(0)
                .unwrap()
                .is_none()
        );
    }
}

#[test]
fn external_local_alias_keeps_its_sheet_and_ordinal() {
    let mut book = alias_book("'[1]Sales'!Outside");
    book.external_books.push(xml::ExternalBook {
        target: "source-data.xlsx".into(),
        sheets: vec!["Data".into(), "Sales".into()],
        names: vec!["Outside".into()],
    });
    let input = edit_part(
        &xlsx_bytes(&book),
        "/xl/externalLinks/externalLink1.xml",
        |bytes| {
            let source = String::from_utf8(std::mem::take(bytes)).unwrap();
            *bytes=source.replace("name=\"Outside\"/>",r#"name="Outside" refersTo="Data!$C$1"/><definedName name="Outside" sheetId="1" refersTo="Sales!$C$1"/>"#)
        .replace("</externalBook>",r#"<sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="C1" t="n"><v>37</v></cell></row></sheetData><sheetData sheetId="1"><row r="1"><cell r="C1" t="n"><v>49</v></cell></row></sheetData></sheetDataSet></externalBook>"#).into_bytes();
        },
    );
    let out = strict_export(&strict_export(&input, FileFormat::Xls), FileFormat::Xlsx);
    let pkg = litchi_xlsx::Package::from_bytes(&out).unwrap();
    let name = &pkg.workbook_ref().defined_names()[0];
    assert!(name.reference.contains("[1]Sales"), "{name:?}");
}

#[test]
fn cached_value_findings_require_a_real_result() {
    use litchi_convert::{Reason, Severity};
    let mut book = alias_book("37");
    book.names[0].function = true;
    let data = edit_part(&xlsx_bytes(&book), "/xl/worksheets/sheet1.xml", |bytes| {
        let raw = String::from_utf8(std::mem::take(bytes)).unwrap();
        *bytes = raw
            .replace("<v>37</v>", "")
            .replace("<v>41</v>", "<v>0</v>")
            .into_bytes();
    });
    for target in [FileFormat::Xlsb, FileFormat::Xls] {
        let output = convert(&data, target, &Options::new()).unwrap();
        let findings = output.report.findings();
        let cell = |column| {
            findings
                .iter()
                .find(|f| {
                    f.category == Category::Formulas
                        && f.location
                            == Location::Cell {
                                sheet: 0,
                                row: 0,
                                column,
                            }
                })
                .unwrap()
        };
        assert_eq!(cell(0).severity, Severity::Dropped);
        assert_eq!(cell(0).reason, Reason::FormulaNotTranslatable);
        assert_eq!(cell(1).reason, Reason::CachedValueOnly);
    }
}

#[test]
fn catalog_edits_cannot_capture_an_operand_by_add_rename_or_rescope() {
    let mut book = alias_book("37");
    book.sheets.push(xml::Sheet::new("West"));
    for mutation in ["add", "rename", "scope", "kind"] {
        let mut source = book.clone();
        let other = if mutation == "scope" {
            "Price"
        } else {
            "OtherPrice"
        };
        source
            .names
            .push(declaration(other, xml::NameScope::Sheet(1), "55"));
        let pkg = litchi_xlsx::Package::from_bytes(&xlsx_bytes(&source)).unwrap();
        let mut proposed = pkg.workbook_ref().defined_names().to_vec();
        match mutation {
            "add" => {
                let mut local = proposed[0].clone();
                local.local_sheet_id = Some(0);
                proposed.push(local);
            },
            "rename" => {
                proposed[2].name = "Price".into();
                proposed[2].local_sheet_id = Some(0);
            },
            "scope" => proposed[2].local_sheet_id = Some(0),
            _ => proposed[0].function = true,
        }
        let mut edit = pkg.edit_worksheet_settings(Default::default()).unwrap();
        assert!(edit.replace_defined_names(&proposed).is_err(), "{mutation}");
        let unchanged = edit.commit().unwrap().into_package();
        assert_eq!(
            unchanged.workbook_ref().defined_names(),
            pkg.workbook_ref().defined_names()
        );
    }
}

#[test]
fn self_book_qualifiers_retain_workbook_and_sheet_dependencies() {
    for scope in [xml::NameScope::Workbook, xml::NameScope::Sheet(0)] {
        for surface in ["cell", "alias", "rule"] {
            let mut book = xml::Workbook::default();
            book.names.push(declaration("TaxValue", scope, "22"));
            let mut sheet = xml::Sheet::new("East");
            let operand = "[0]!TaxValue";
            match surface {
                "alias" => book.names.push(declaration(
                    "OtherValue",
                    xml::NameScope::Workbook,
                    "[0]!TaxValue+1",
                )),
                "cell" => sheet.cells.push(operand_cell(0, operand, 22.)),
                _ => add_rules(&mut sheet, operand),
            }
            book.sheets.push(sheet);
            let part = if surface == "alias" {
                "/xl/workbook.xml"
            } else {
                "/xl/worksheets/sheet1.xml"
            };
            let input = edit_part(&xlsx_bytes(&book), part, |bytes| {
                let raw = String::from_utf8(std::mem::take(bytes)).unwrap();
                let qualified = raw.replace(">TaxValue", ">[0]!TaxValue");
                assert!(qualified.contains("[0]!TaxValue"));
                *bytes = qualified.into_bytes();
            });
            let pkg = litchi_xlsx::Package::from_bytes(&input).unwrap();
            assert!(
                pkg.workbook_ref()
                    .defined_name_dependency(0)
                    .unwrap()
                    .is_some(),
                "{scope:?} {surface}"
            );
        }
    }
}

#[test]
fn print_name_clears_and_catalog_replacements_are_atomic() {
    for built in [xml::BuiltinName::PrintArea, xml::BuiltinName::PrintTitles] {
        let mut book = xml::Workbook::default();
        let mut name = declaration(built.name(), xml::NameScope::Sheet(0), "East!$A$1:$B$12");
        name.builtin = Some(built);
        book.names.push(name);
        let mut sheet = xml::Sheet::new("East");
        add_rules(&mut sheet, &format!("ROWS(_xlnm.{})", built.name()));
        book.sheets.push(sheet);
        let pkg = litchi_xlsx::Package::from_bytes(&xlsx_bytes(&book)).unwrap();
        let mut edit = pkg.edit_worksheet_settings(Default::default()).unwrap();
        if built == xml::BuiltinName::PrintArea {
            assert!(edit.set_print_areas(0, &[]).is_err());
        }
        assert!(edit.replace_defined_names(&[]).is_err());
        assert_eq!(
            edit.commit()
                .unwrap()
                .into_package()
                .workbook_ref()
                .defined_names()
                .len(),
            1
        );
        let mut semantic = pkg.edit().unwrap();
        assert!(semantic.clear_defined_names().is_err());
    }
}

#[test]
fn chart_values_and_categories_bind_workbook_names_even_when_hidden() {
    let template = include_bytes!("../../../test-data/ooxml/xlsx/SimpleScatterChart.xlsx");
    for (series, hidden) in [("Sheet1!$B$2:$B$3", 0), ("Sheet1!$A$2:$A$3", 1)] {
        let bytes = edit_part(template, "/xl/workbook.xml", |data| {
            let raw = String::from_utf8(std::mem::take(data)).unwrap();
            *data=raw.replace("</sheets>",&format!(r#"</sheets><definedNames><definedName name="ChartData" hidden="{hidden}">{series}</definedName><definedName name="ChartData" localSheetId="0">13</definedName></definedNames>"#)).into_bytes();
        });
        let input = edit_part(&bytes, "/xl/charts/chart1.xml", |data| {
            let raw = String::from_utf8(std::mem::take(data)).unwrap();
            *data = raw.replace(series, "ChartData").into_bytes();
        });
        let pkg = litchi_xlsx::Package::from_bytes(&input).unwrap();
        let wb = pkg.workbook_ref();
        assert!(wb.defined_name_dependency(0).unwrap().is_some());
        assert!(wb.defined_name_dependency(1).unwrap().is_none());
        let mut edit = pkg.edit_worksheet_settings(Default::default()).unwrap();
        assert!(
            edit.replace_defined_names(&wb.defined_names()[1..])
                .is_err()
        );
    }
}

#[test]
fn mixed_stop_rules_use_one_worksheet_priority_order() {
    for mask in 1..7 {
        let mut book = xml::Workbook::default();
        let mut sheet = xml::Sheet::new("East");
        for (i, col) in [1, 2, 1].into_iter().enumerate() {
            sheet.conditional_formats.push(xml::ConditionalFormat {
                ranges: vec![xml::Range::new(1, col, 1, col)],
                rule: xml::CfRule::Expression(text::parse(&format!("A1>{i}")).unwrap()),
                style: Default::default(),
                stop_if_true: mask & (1 << i) != 0,
            });
        }
        book.sheets.push(sheet);
        let out = strict_export(
            &strict_export(&xlsx_bytes(&book), FileFormat::Xls),
            FileFormat::Xlsx,
        );
        let pkg = litchi_xlsx::Package::from_bytes(&out).unwrap();
        let mut rules = pkg
            .workbook_ref()
            .sheets()
            .next()
            .unwrap()
            .conditional_formattings()
            .unwrap()
            .into_iter()
            .flat_map(|g| g.rules)
            .collect::<Vec<_>>();
        rules.sort_by_key(|r| r.priority);
        assert_eq!(rules.len(), 3);
        for (i, rule) in rules.iter().enumerate() {
            assert!(
                rule.formulas[0].contains(&format!(">{i}")),
                "{mask} {rules:?}"
            );
            assert_eq!(rule.stop_if_true, mask & (1 << i) != 0);
        }
    }
}

#[cfg(feature = "ods")]
#[test]
fn ods_cannot_reinterpret_function_or_procedure_operands_as_values() {
    let input = xlsx_bytes(&alias_book("37"));
    for attr in ["vbProcedure", "xlm", "function"] {
        let source = edit_part(&input, "/xl/workbook.xml", |bytes| {
            let raw = String::from_utf8(std::mem::take(bytes)).unwrap();
            *bytes = raw
                .replace("name=\"Price\"", &format!("name=\"Price\" {attr}=\"1\""))
                .into_bytes();
        });
        assert_unavailable_consumers(&source, FileFormat::Ods);
    }
}

#[test]
fn unavailable_rule_locations_follow_source_order_before_sorting() {
    let mut book = alias_book("37");
    book.names[0].function = true;
    let rules = &mut book.sheets[0].conditional_formats;
    let mut good = rules[0].clone();
    good.rule = xml::CfRule::Expression(text::parse("A1>2").unwrap());
    rules.insert(0, good);
    let input = edit_part(&xlsx_bytes(&book), "/xl/worksheets/sheet1.xml", |bytes| {
        let raw = String::from_utf8(std::mem::take(bytes)).unwrap();
        *bytes = raw.replace("priority=\"1\"", "priority=\"4\"").into_bytes();
    });
    for target in [FileFormat::Xls, FileFormat::Xlsb] {
        let out = convert(&input, target, &Options::new()).unwrap();
        let rules = out
            .report
            .findings()
            .iter()
            .filter(|f| f.category == Category::ConditionalFormatting)
            .collect::<Vec<_>>();
        assert_eq!(rules.len(), 1);
        assert_eq!(
            rules[0].location,
            Location::SheetObject { sheet: 0, index: 1 }
        );
    }
}

#[test]
fn biff_encoding_failures_invalidate_alias_chains_cells_and_rules() {
    for formula in ["East!$C$70000+37", "East!$IW$1+37"] {
        let mut book = alias_book(formula);
        for forward in [false, true] {
            if forward {
                book.names.reverse();
            }
            assert_unavailable_consumers(&xlsx_bytes(&book), FileFormat::Xls);
        }
    }
}

#[test]
fn source_backed_and_semantic_edits_guard_formula_groups_and_print_definitions() {
    use std::sync::Arc;
    for surface in ["array", "shared", "print", "alias"] {
        let mut book = xml::Workbook::default();
        book.names
            .push(declaration("TaxValue", xml::NameScope::Workbook, "22"));
        let mut sheet = xml::Sheet::new("East");
        if surface == "print" {
            let mut name = declaration("Print_Area", xml::NameScope::Sheet(0), "TaxValue");
            name.builtin = Some(xml::BuiltinName::PrintArea);
            book.names.push(name);
        } else if surface == "alias" {
            book.names.push(declaration(
                "FinalTax",
                xml::NameScope::Workbook,
                "TaxValue+2",
            ));
        } else {
            sheet.cells.push(operand_cell(0, "TaxValue", 22.));
        }
        book.sheets.push(sheet);
        let input = edit_part(&xlsx_bytes(&book), "/xl/worksheets/sheet1.xml", |bytes| {
            if matches!(surface, "array" | "shared") {
                let raw = String::from_utf8(std::mem::take(bytes)).unwrap();
                let index = if surface == "shared" {
                    r#" si="0""#
                } else {
                    ""
                };
                let xml = raw.replace(
                    "<f>TaxValue</f>",
                    &format!(r#"<f t="{surface}" ref="A1:A2"{index}>[0]!TaxValue</f>"#),
                );
                assert_ne!(raw, xml);
                *bytes = xml.into_bytes();
            }
        });
        let pkg = litchi_xlsx::Package::from_bytes(&input).unwrap();
        let mut proposed = pkg.workbook_ref().defined_names().to_vec();
        let mut local = proposed[0].clone();
        local.reference = "39".into();
        local.local_sheet_id = Some(0);
        proposed.push(local);
        let mut edit = pkg.edit().unwrap();
        assert!(
            matches!(
                edit.replace_defined_names(proposed.clone()),
                Err(litchi_xlsx::Error::Refused(_))
            ),
            "{surface}"
        );
        let source = litchi_xlsx::SourceBackedWorkbook::from_read_at(Arc::new(
            litchi_core::OwnedSource::new(input),
        ))
        .unwrap();
        let mut staged = source.edit_defined_names().unwrap();
        assert!(
            matches!(
                staged.replace(proposed),
                Err(litchi_xlsx::Error::Refused(_))
            ),
            "{surface}"
        );
        assert_eq!(
            staged.defined_names().unwrap(),
            pkg.workbook_ref().defined_names()
        );
    }
}

#[test]
fn catalog_changes_compare_lexical_scopes_across_a_moved_alias_and_ignore_position_shifts() {
    let mut book = alias_book("37");
    book.sheets.push(xml::Sheet::new("West"));
    book.names
        .insert(0, declaration("Ignored", xml::NameScope::Workbook, "3"));
    book.names
        .push(declaration("Price", xml::NameScope::Sheet(1), "42"));
    book.sheets[0].cells.clear();
    book.sheets[0].validations.clear();
    book.sheets[0].conditional_formats.clear();
    let pkg = litchi_xlsx::Package::from_bytes(&xlsx_bytes(&book)).unwrap();
    let mut edit = pkg.edit_worksheet_settings(Default::default()).unwrap();
    let mut proposed = pkg.workbook_ref().defined_names()[1..].to_vec();
    assert!(edit.replace_defined_names(&proposed).unwrap());
    proposed[1].local_sheet_id = Some(1);
    assert!(edit.replace_defined_names(&proposed).is_err());
    proposed[1].local_sheet_id = None;
    proposed[1].comment = Some("Total".into());
    assert!(edit.replace_defined_names(&proposed).unwrap());
    assert_eq!(
        edit.commit()
            .unwrap()
            .into_package()
            .workbook_ref()
            .defined_names(),
        proposed
    );
}

#[test]
fn replay_rechecks_formula_bindings_on_the_recipient() {
    use std::sync::Arc;
    let mut book = alias_book("37");
    let target = xlsx_bytes(&book);
    book.sheets[0].cells.clear();
    book.sheets[0].conditional_formats.clear();
    book.sheets[0].validations.clear();
    let base = xlsx_bytes(&book);
    let pkg = litchi_xlsx::Package::from_bytes(&base).unwrap();
    let mut proposed = pkg.workbook_ref().defined_names().to_vec();
    proposed.pop();
    let mut edit = pkg.edit().unwrap();
    edit.replace_defined_names(proposed.clone()).unwrap();
    let commit = edit.commit().unwrap();
    let receiver = litchi_xlsx::Package::from_bytes(&target).unwrap();
    assert!(receiver.apply(commit.patch()).is_err());
    let open = |b| {
        litchi_xlsx::SourceBackedWorkbook::from_read_at(Arc::new(litchi_core::OwnedSource::new(b)))
            .unwrap()
    };
    let mut edit = open(base).edit_defined_names().unwrap();
    edit.replace(proposed).unwrap();
    let commit = edit.commit().unwrap();
    assert!(open(target).apply_defined_names(commit.patch()).is_err());
}

#[test]
fn binary_name_edit_guards_chart_bindings_and_disambiguates_user_spelling() {
    use litchi_xlsb::builder::chart::{Anchor, Chart};
    use litchi_xlsb::named_ranges::Definition;
    let mut builder = Builder::new();
    builder.add_named_range(
        Definition::new("ChartValues".into(), None).with_formula(vec![0x1e, 13, 0]),
    );
    builder.add_builtin_named_range(
        Definition::new("Criteria".into(), None).with_formula(vec![0x1e, 7, 0]),
    );
    let mut sheet = Worksheet::new("Data");
    sheet
        .add_chart(
            Chart::bar_chart(
                "Values",
                "Data!$A$1:$A$2",
                "Data!$B$1:$B$2",
                Anchor::new(0, 0, 7, 12),
            )
            .unwrap(),
        )
        .unwrap();
    builder.add_worksheet(sheet);
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let bytes = edit_part(&bytes, "/xl/charts/chart1.xml", |part| {
        let xml = String::from_utf8(std::mem::take(part)).unwrap();
        let changed = xml.replace("Data!$B$1:$B$2", "ChartValues");
        assert_ne!(xml, changed);
        *part = changed.into_bytes();
    });
    let package = litchi_xlsb::Package::from_bytes(&bytes).unwrap();
    let mut edit = package.edit().unwrap();
    assert!(edit.remove_defined_name("ChartValues", None).is_err());
    edit.remove_defined_name("Criteria", None).unwrap();
    let out = edit.commit().unwrap().into_package();
    let entries = out.workbook().unwrap().defined_name_entries().unwrap();
    assert_eq!(entries.len(), 2);
    assert!(entries[1].built_in);
}

#[cfg(feature = "ods")]
fn odf_content(book: &xml::Workbook) -> String {
    let biff = strict_export(&xlsx_bytes(book), FileFormat::Xls);
    let result = convert(&biff, FileFormat::Ods, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings()
            .iter()
            .all(|f| f.category != Category::Formulas
                && !(f.category == Category::DefinedNames
                    && f.severity == litchi_convert::Severity::Dropped)),
        "{:?}",
        result.report.findings()
    );
    litchi_ods::Package::from_bytes(&result.output)
        .unwrap()
        .workbook()
        .unwrap()
        .content_xml()
        .to_owned()
}

#[cfg(feature = "ods")]
#[test]
fn ods_names_keep_the_local_sheet_selected_by_a_biff_ordinal() {
    for (other, formula, expected, array) in [
        ("Other Tab", "'Other Tab'!Rate", 7., false),
        ("Other", "SUM(Other!Rate*{1,2})", 21., true),
    ] {
        let mut book = xml::Workbook::default();
        book.names
            .push(declaration("Rate", xml::NameScope::Workbook, "13"));
        book.names
            .push(declaration("Rate", xml::NameScope::Sheet(1), "7"));
        let mut first = xml::Sheet::new("Data");
        let mut cell = operand_cell(0, formula, expected);
        if array {
            cell.formula.as_mut().unwrap().kind =
                xml::FormulaKind::Array(xml::Range::new(0, 0, 0, 0));
        }
        first.cells.push(cell);
        first.cells.push(operand_cell(1, "Rate", 13.));
        book.sheets.extend([first, xml::Sheet::new(other)]);
        let xml = odf_content(&book).replace("&apos;", "'");
        assert!(xml.contains(&format!("$'{other}'.Rate")), "{xml}");
    }
}

#[cfg(feature = "ods")]
#[test]
fn ods_names_keep_each_local_operand_in_a_forward_workbook_alias() {
    let mut book = xml::Workbook::default();
    book.names.push(declaration(
        "Total",
        xml::NameScope::Workbook,
        "Third!Cost+Other!Cost",
    ));
    for (i, n) in ["Data", "Other", "Third"].into_iter().enumerate() {
        let mut tab = xml::Sheet::new(n);
        if i != 0 {
            book.names.push(declaration(
                "Cost",
                xml::NameScope::Sheet(i),
                if i == 1 { "4" } else { "6" },
            ));
        }
        tab.cells.push(operand_cell(
            0,
            ["Total", "Total+1", "Cost"][i],
            [10., 11., 6.][i],
        ));
        book.sheets.push(tab);
    }
    let xml = odf_content(&book).replace("&apos;", "'");
    assert!(xml.contains("$'Third'.Cost+$'Other'.Cost"), "{xml}");
}

#[cfg(feature = "ods")]
fn ods_name_loss(book: &xml::Workbook, consumers: &[(usize, f64)], alias: Option<usize>) {
    let mut bytes = xlsx_bytes(book);
    for i in 1..=book.sheets.len() {
        bytes = edit_part(&bytes, &format!("/xl/worksheets/sheet{i}.xml"), |part| {
            let mut xml = String::from_utf8(std::mem::take(part)).unwrap();
            if let Some(start) = xml.find("<pageMargins") {
                let end = start + xml[start..].find("/>").unwrap() + 2;
                xml.replace_range(start..end, "");
            }
            *part = xml.into_bytes();
        });
    }
    let expected = alias.map_or(
        Location::Cell {
            sheet: consumers[0].0,
            row: 0,
            column: 0,
        },
        |index| Location::DefinedName { index },
    );
    let strict = convert(
        &bytes,
        FileFormat::Ods,
        &Options::new().on_loss(OnLoss::Fail),
    );
    assert!(matches!(strict,Err(Error::LossRefused{finding}) if finding.location==expected));
    let permissive = convert(&bytes, FileFormat::Ods, &Options::new()).unwrap();
    let findings = permissive.report.findings();
    let ods = litchi_ods::Package::from_bytes(&permissive.output)
        .unwrap()
        .workbook()
        .unwrap();
    for &(sheet, value) in consumers {
        let cell = ods.sheets()[sheet].cell(0, 0).unwrap();
        assert_eq!(cell.value, litchi_ods::CellValue::Number(value));
        assert!(cell.formula.is_none());
        assert!(
            findings.iter().any(|f| f.category == Category::Formulas
                && f.location
                    == Location::Cell {
                        sheet,
                        row: 0,
                        column: 0
                    }
                && f.reason == litchi_convert::Reason::CachedValueOnly),
            "{findings:?}"
        );
    }
}

#[cfg(feature = "ods")]
#[test]
fn ods_names_report_first_sheet_capture_of_workbook_aliases() {
    let mut book = xml::Workbook::default();
    book.names
        .push(declaration("Rate", xml::NameScope::Workbook, "13"));
    book.names
        .push(declaration("Rate", xml::NameScope::Sheet(0), "7"));
    book.names
        .push(declaration("Twice", xml::NameScope::Workbook, "Rate*2"));
    book.names
        .push(declaration("Alias", xml::NameScope::Workbook, "Twice"));
    for (i, n) in ["Data", "Other"].into_iter().enumerate() {
        let mut sheet = xml::Sheet::new(n);
        sheet
            .cells
            .push(operand_cell(0, ["Twice", "Alias"][i], 14.));
        book.sheets.push(sheet);
    }
    ods_name_loss(&book, &[(0, 14.), (1, 14.)], Some(2));
}

#[cfg(feature = "ods")]
#[test]
fn ods_names_report_builtins_in_cells_and_aliases() {
    for alias in [false, true] {
        let mut book = xml::Workbook::default();
        let mut area = declaration("Print_Area", xml::NameScope::Sheet(0), "Data!$A$1:$B$12");
        area.builtin = Some(xml::BuiltinName::PrintArea);
        book.names.push(area);
        book.sheets
            .extend([xml::Sheet::new("Data"), xml::Sheet::new("Other")]);
        if alias {
            book.names.push(declaration(
                "Twice",
                xml::NameScope::Workbook,
                "ROWS(Data!_xlnm.Print_Area)*2",
            ));
            book.sheets[0].cells.push(operand_cell(0, "Twice", 24.));
            ods_name_loss(&book, &[(0, 24.)], Some(1));
        } else {
            book.sheets[1]
                .cells
                .push(operand_cell(0, "ROWS(Data!_xlnm.Print_Area)", 12.));
            ods_name_loss(&book, &[(1, 12.)], None);
        }
    }
}

#[test]
fn transfer_follows_reordered_deep_aliases_and_checks_the_tail() {
    let original = transfer_source(
        &[("BaseCost", 0, 13), ("Total", 0x23, 1), ("Price", 0x23, 2)],
        3,
    );
    for (base, allowed) in [(13, true), (14, false)] {
        let target = transfer_source(
            &[
                ("Pad", 0, 1),
                ("basecost", 0, base),
                ("TOTAL", 0x23, 2),
                ("Price", 0x23, 3),
            ],
            4,
        );
        transfer_name(&original, &target, allowed);
    }
    let absent = transfer_source(&[("Other", 0, 13)], 1);
    transfer_name(&original, &absent, false);
    let hidden = edit_part(&original.to_bytes().unwrap(), "/xl/workbook.bin", |blob| {
        use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
        let old = std::mem::take(blob);
        let mut encoder = Encoder::new(blob, Limits::DEFAULT);
        for record in Records::new(&old, Limits::DEFAULT).map(Result::unwrap) {
            let mut payload = record.payload().to_vec();
            if record.kind() == kind::NAME {
                payload[0] |= 1;
            }
            encoder.write_record(record.kind(), &payload).unwrap();
        }
    });
    transfer_name(
        &original,
        &litchi_xlsb::Package::from_bytes(&hidden).unwrap(),
        true,
    );
}

#[test]
fn legacy_name_spellings_that_are_now_cell_addresses_stay_bound() {
    use litchi_sheet::formula::NameRef;
    use litchi_xls::writer::book as native;
    for spelling in ["TAX2010", "IW1", "LOG10"] {
        let mut book = native::Book::default();
        book.names.push(native::DefinedName {
            name: spelling.into(),
            scope: native::NameScope::Workbook,
            builtin: None,
            hidden: false,
            function: false,
            formula: Some(Expr::Number(13.)),
        });
        let mut tab = native::Sheet::new("Data");
        let mut formula = native::Formula::parse("Rate*2").unwrap();
        formula.expr.walk_mut(&mut |node| {
            if matches!(node, Expr::Name(_)) {
                *node = Expr::Name(NameRef {
                    scope: SheetScope::Local,
                    name: spelling.into(),
                });
            }
        });
        tab.cells.push(native::Cell {
            row: 0,
            column: 0,
            xf: 0,
            value: native::Value::Number(26.),
            formula: Some(Box::new(formula)),
        });
        book.sheets.push(tab);
        let bytes = native::write(&book).unwrap().package.to_bytes().unwrap();
        let out = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
        assert!(
            out.report
                .findings()
                .iter()
                .any(|f| f.category == Category::DefinedNames
                    && f.reason == litchi_convert::Reason::Approximated)
        );
        let pkg = litchi_xlsx::Package::from_bytes(&out.output).unwrap();
        let new_name = &pkg.workbook_ref().defined_names()[0].name;
        assert_eq!(new_name, &format!("_{spelling}"));
        let sheet = pkg.workbook_ref().sheets().next().unwrap();
        let (_, cell) = sheet
            .cells(sheet.stored_extent().unwrap().unwrap())
            .unwrap()
            .next()
            .unwrap();
        assert!(matches!(cell,litchi_xlsx::Cell::Formula(f) if f.text().contains(new_name)));
        assert!(matches!(
            convert(
                &bytes,
                FileFormat::Xlsx,
                &Options::new().on_loss(OnLoss::Fail)
            ),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn catalog_change_checks_extended_rule_owners_and_hidden_aliases() {
    const CF: &str = r#"<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="2" id="{00000000-0000-0000-0000-000000000001}"><xm:f>Other!Rate&gt;5</xm:f><x14:dxf><font><b/></font></x14:dxf></x14:cfRule><xm:sqref>D4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>"#;
    const DV: &str = r#"<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Other!Rate</xm:f></x14:formula1><xm:sqref>D4</xm:sqref></x14:dataValidation></x14:dataValidations></ext>"#;
    for extra in [CF, DV] {
        let mut book = xml::Workbook::default();
        book.names
            .push(declaration("Rate", xml::NameScope::Workbook, "13"));
        let mut local = declaration("Rate", xml::NameScope::Sheet(1), "Other!$A$1:$A$3");
        local.hidden = true;
        book.names.push(local);
        book.sheets.extend([
            xml::Sheet::new("Data"),
            xml::Sheet::new("Other"),
            xml::Sheet::new("Third"),
        ]);
        let input = edit_part(&xlsx_bytes(&book), "/xl/worksheets/sheet3.xml", |blob| {
            let raw = String::from_utf8(std::mem::take(blob)).unwrap();
            *blob=raw.replace("</worksheet>",&format!(r#"<extLst xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">{extra}</extLst></worksheet>"#)).into_bytes();
        });
        let pkg = litchi_xlsx::Package::from_bytes(&input).unwrap();
        let wb = pkg.workbook_ref();
        assert_eq!(wb.defined_name_dependency(0).unwrap(), None);
        assert!(
            wb.defined_name_dependency(1)
                .unwrap()
                .unwrap()
                .starts_with("/sheet[3]/")
        );
    }
}

#[test]
fn name_operands_in_visual_thresholds_text_rules_and_validation_lists() {
    let mut book = xml::Workbook::default();
    book.sheets
        .extend([xml::Sheet::new("Data"), xml::Sheet::new("Other")]);
    book.names.push(declaration(
        "Rate",
        xml::NameScope::Workbook,
        "Other!$A$1:$A$3",
    ));
    book.names
        .push(declaration("Unused", xml::NameScope::Sheet(0), "13"));
    for operand in [
        r#"<conditionalFormatting sqref="D4"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="formula" val="Rate"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>"#,
        r#"<conditionalFormatting sqref="D4"><cfRule type="containsText" priority="1" operator="containsText" text="ab"><formula>NOT(ISERROR(SEARCH(Rate,A1)))</formula></cfRule></conditionalFormatting>"#,
        r#"<dataValidations count="1"><dataValidation type="list" sqref="D4"><formula1>Rate</formula1></dataValidation></dataValidations>"#,
    ] {
        let input = edit_part(&xlsx_bytes(&book), "/xl/worksheets/sheet1.xml", |blob| {
            let raw = String::from_utf8(std::mem::take(blob)).unwrap();
            *blob = raw
                .replace("</worksheet>", &format!("{operand}</worksheet>"))
                .into_bytes();
        });
        let pkg = litchi_xlsx::Package::from_bytes(&input).unwrap();
        let wb = pkg.workbook_ref();
        let path = wb.defined_name_dependency(0).unwrap().unwrap();
        let mut names = wb.defined_names().to_vec();
        names[1].name = "Rate".into();
        assert_eq!(
            wb.defined_name_change_dependency(&names).unwrap(),
            Some(path)
        );
        assert!(pkg.edit().unwrap().replace_defined_names(names).is_err());
    }
}

#[test]
fn chart_qualifiers_select_the_workbook_or_local_declaration() {
    let template = include_bytes!("../../../test-data/ooxml/xlsx/SimpleScatterChart.xlsx");
    let names = edit_part(template, "/xl/workbook.xml", |blob| {
        let raw = String::from_utf8(std::mem::take(blob)).unwrap();
        *blob=raw.replace("</sheets>",r#"</sheets><definedNames><definedName name="Series">Sheet1!$A$2:$A$3</definedName><definedName name="Series" localSheetId="0">Sheet1!$B$2:$B$3</definedName></definedNames>"#).into_bytes();
    });
    for (operand, index) in [("Series", 0), ("[0]!Series", 0), ("Sheet1!Series", 1)] {
        let input = edit_part(&names, "/xl/charts/chart1.xml", |blob| {
            let raw = String::from_utf8(std::mem::take(blob)).unwrap();
            *blob = raw.replace("Sheet1!$B$2:$B$3", operand).into_bytes();
        });
        let pkg = litchi_xlsx::Package::from_bytes(&input).unwrap();
        let wb = pkg.workbook_ref();
        assert_eq!(
            wb.defined_name_dependency(index).unwrap().as_deref(),
            Some("/xl/charts/chart1.xml")
        );
        assert!(wb.defined_name_dependency(1 - index).unwrap().is_none());
    }
}
