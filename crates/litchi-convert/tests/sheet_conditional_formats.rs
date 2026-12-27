//! Conditional formats keep their tests and styles between the workbook
//! formats.
#![cfg(feature = "sheet")]

use litchi_convert::{Category, FileFormat, Options, Severity, convert};
use litchi_xlsx::conditional_formatting::{DifferentialRef, Kind, Rule};
use std::path::Path;

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name),
    )
    .unwrap()
}

fn to(bytes: &[u8], format: FileFormat) -> litchi_convert::Converted<Vec<u8>> {
    convert(bytes, format, &Options::new()).unwrap()
}

/// The range, kind, formulas and style of each rule of the first worksheet,
/// in the order of their priorities.
fn rules(xlsx: &[u8]) -> Vec<(String, Kind, Vec<String>, String)> {
    let package = litchi_xlsx::Package::from_bytes(xlsx).unwrap();
    let book = package.workbook();
    let styles = book.differential_formats().unwrap();
    let sheet = book.sheets().next().unwrap();
    let mut rules: Vec<(i32, _)> = Vec::new();
    for group in sheet.conditional_formattings().unwrap().iter() {
        for rule in &group.rules {
            // The Office 2010 part of a data bar has no priority of its own.
            let Some(priority) = rule.priority else {
                continue;
            };
            let ranges: Vec<_> = group.ranges.iter().map(|range| range.as_str()).collect();
            let style = style(rule, &styles);
            rules.push((
                priority,
                (
                    ranges.join(" "),
                    rule.rule_type.unwrap(),
                    rule.formulas.to_vec(),
                    style,
                ),
            ));
        }
    }
    rules.sort_by_key(|(priority, _)| *priority);
    rules.into_iter().map(|(_, rule)| rule).collect()
}

fn style(rule: &Rule, styles: &[litchi_xlsx::conditional_formatting::Differential]) -> String {
    match &rule.differential_format {
        Some(DifferentialRef::StylesIndex(at)) => {
            String::from_utf8(styles[*at as usize].raw_xml().to_vec()).unwrap()
        },
        _ => String::new(),
    }
}

#[test]
fn an_excel_binary_workbook_keeps_a_comparison_with_its_fill() {
    let source = fixture("ooxml/xlsb/cond_format.xlsb");
    for hop in [None, Some(FileFormat::Xls)] {
        let mut bytes = source.clone();
        if let Some(format) = hop {
            let result = to(&bytes, format);
            let mut findings = result.report.findings_in(Category::ConditionalFormatting);
            assert!(findings.next().is_none());
            bytes = result.output;
        }
        let result = to(&bytes, FileFormat::Xlsx);
        let found = rules(&result.output);
        assert_eq!(found.len(), 1, "{hop:?}");
        let (range, kind, formulas, style) = &found[0];
        assert_eq!((range.as_str(), *kind), ("E3:E18", Kind::CellIs));
        assert_eq!(formulas, &["5"]);
        // Excel paints a solid differential fill in its background color.
        assert!(style.contains(r#"<bgColor rgb="FFFFFF00""#), "{style}");
    }
}

#[test]
fn an_excel_binary_workbook_keeps_every_rule_in_order() {
    let source = fixture("microsoft-office/excel/excel-conditional-drawings.xlsb");
    let result = to(&source, FileFormat::Xlsx);
    let found = rules(&result.output);
    let kinds: Vec<_> = found.iter().map(|rule| (rule.0.as_str(), rule.1)).collect();
    assert_eq!(
        kinds,
        [
            ("I3:I8", Kind::Expression),
            ("I3:I8", Kind::Expression),
            ("H3:H8", Kind::ColorScale),
            ("E3:E8", Kind::Expression),
            ("D3:D8", Kind::IconSet),
            ("C3:C8", Kind::ColorScale),
            ("B3:B8", Kind::DataBar),
        ]
    );
    assert!(found[0].3.contains("FFC6EFCE"), "{}", found[0].3);
}

#[test]
fn styles_ranks_and_visual_rules_survive_the_binary_format() {
    // Icon sets with a formula or an Office 2010 icon and tests for
    // duplicates have no place yet.
    for (name, lost) in [
        (
            "ooxml/xlsx/NewStyleConditionalFormattings.xlsx",
            &["U2:U17", "T2:T17", "Q2:Q17"][..],
        ),
        (
            "microsoft-office/excel/excel-conditional-drawings.xlsx",
            &["F3:F8"],
        ),
    ] {
        let binary = to(&fixture(name), FileFormat::Xlsb);
        let there = rules(&to(&binary.output, FileFormat::Xlsx).output);
        let mut source = rules(&fixture(name));
        source.retain(|rule| {
            !matches!(rule.1, Kind::IconSet | Kind::DuplicateValues)
                || !lost.contains(&rule.0.as_str())
        });
        let dropped = binary
            .report
            .findings_in(Category::ConditionalFormatting)
            .filter(|finding| finding.severity == Severity::Dropped)
            .count();
        assert_eq!(dropped, lost.len(), "{name}");
        let kinds = |rules: &[(String, Kind, Vec<String>, String)]| {
            rules
                .iter()
                .map(|rule| (rule.0.clone(), rule.1))
                .collect::<Vec<_>>()
        };
        assert_eq!(kinds(&there), kinds(&source), "{name}");
    }
}

/// A workbook with one rule per style on its own cell of column A.
fn authored(rules: Vec<(litchi_xlsx::authoring::CfRule, litchi_xlsx::authoring::Dxf)>) -> Vec<u8> {
    use litchi_xlsx::authoring as x;
    let mut sheet = x::Sheet::new("Data");
    for (row, (rule, style)) in rules.into_iter().enumerate() {
        let row = u32::try_from(row).unwrap();
        sheet.conditional_formats.push(x::ConditionalFormat {
            ranges: vec![x::Range {
                first_row: row,
                first_column: 0,
                last_row: row,
                last_column: 0,
            }],
            rule,
            style,
            stop_if_true: false,
        });
    }
    let mut book = x::Workbook::default();
    book.sheets.push(sheet);
    x::write(&book, &x::Options::default()).unwrap()
}

#[test]
fn what_a_legacy_rule_cannot_format_is_reported() {
    use litchi_xlsx::authoring as x;
    let rule = || x::CfRule::Expression(litchi_sheet::formula::text::parse("A1>1").unwrap());
    let theme = x::Color::Theme { slot: 4, tint: 0 };
    let kept = x::Dxf {
        bold: Some(true),
        font_color: Some(x::Color::Rgb(litchi_core::RGBColor::new(255, 0, 0))),
        ..x::Dxf::default()
    };
    let lost = [
        x::Dxf {
            font_color: Some(theme),
            ..x::Dxf::default()
        },
        x::Dxf {
            border: Some(x::Border {
                left: x::Line {
                    style: x::LineStyle::Thin,
                    color: x::Color::Auto,
                },
                ..x::Border::default()
            }),
            bold: Some(true),
            ..x::Dxf::default()
        },
        x::Dxf {
            number_format: Some((164, "0.0".into())),
            ..x::Dxf::default()
        },
    ];
    let input = authored(vec![(rule(), kept.clone())]);
    let mut result = to(&input, FileFormat::Xls);
    assert!(
        result
            .report
            .findings_in(Category::ConditionalFormatting)
            .next()
            .is_none()
    );
    for style in lost {
        let input = authored(vec![(rule(), kept.clone()), (rule(), style.clone())]);
        result = to(&input, FileFormat::Xls);
        let lines = result
            .report
            .findings_in(Category::ConditionalFormatting)
            .count();
        assert_eq!(lines, 1, "{style:?}");
    }
}

#[test]
fn a_rule_that_excel_does_not_open_is_left_out_and_reported() {
    use litchi_xlsx::authoring as x;
    let parse = |formula| litchi_sheet::formula::text::parse(formula).unwrap();
    let style = x::Dxf {
        bold: Some(true),
        ..x::Dxf::default()
    };
    let equal = |formula| x::CfRule::CellIs {
        operator: x::CompareOp::Equal,
        formulas: vec![parse(formula)],
    };
    // The XLSX writer also refuses these operators. Inject them into
    // the source XML to exercise conversion of an existing file.
    let source = authored(vec![
        (
            x::CfRule::Expression(parse("SUM($B$1,$C$1)>0")),
            style.clone(),
        ),
        (equal("SUM(B1:C2,C1:C3)"), style.clone()),
        (equal("$B$1:$C$1"), style),
    ]);
    let mut package = litchi_opc::OpcPackage::from_bytes(&source, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob())
        .unwrap()
        .replace("SUM($B$1,$C$1)", "SUM(($B$1,$C$1))")
        .replace("SUM(B1:C2,C1:C3)", "SUM(B1:C2 C1:C3)");
    package
        .replace_part_payloads(vec![(uri, xml.into_bytes())])
        .unwrap();
    let mut input = Vec::new();
    package.write_to(&mut input).unwrap();
    let result = to(&input, FileFormat::Xls);
    let reported = result.report.findings_in(Category::ConditionalFormatting);
    assert_eq!(reported.count(), 2);
    // Excel opens the area because of the parentheses after it.
    let area = [0x45, 0, 0, 0, 0, 1, 0, 2, 0, 0x15];
    assert!(result.output.windows(area.len()).any(|bytes| bytes == area));
    let kept = rules(&to(&result.output, FileFormat::Xlsx).output);
    assert_eq!(kept.len(), 1);
    assert_eq!(kept[0].2, ["$B$1:$C$1"]);
}
