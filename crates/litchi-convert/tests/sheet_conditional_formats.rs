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
