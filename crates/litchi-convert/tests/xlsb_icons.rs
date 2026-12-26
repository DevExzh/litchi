//! Excel's workbook saved in three formats provides an independent direction oracle.
#![cfg(feature = "sheet")]
use litchi_convert::{Category, FileFormat, Options, Severity, convert};
use litchi_opc::PackURI;
use litchi_xlsb::conditional_formatting as cf;
use litchi_xlsb::raw::{Limits, Records, kind};

const XLS: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xls");
const XLSX: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsx");
const XLSB: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb");

fn icons(bytes: &[u8]) -> (Vec<u8>, Vec<Vec<u8>>) {
    let package = litchi_xlsb::Package::from_bytes(bytes).unwrap();
    let part = package
        .opc_package()
        .get_part(&PackURI::new("/xl/worksheets/sheet1.bin").unwrap())
        .unwrap();
    let mut records = Records::new(part.blob(), Limits::DEFAULT).map(Result::unwrap);
    let header = records.find(|r| r.kind() == kind::BEGIN_ICON_SET).unwrap();
    let values = records
        .take_while(|r| r.kind() == kind::CFVO)
        .map(|r| r.payload().to_vec())
        .collect();
    (header.payload().to_vec(), values)
}

fn binary(input: &[u8]) -> Vec<u8> {
    convert(input, FileFormat::Xlsb, &Options::new())
        .unwrap()
        .output
}

#[test]
fn excel_twins_agree_on_the_icon_set_and_threshold_bytes() {
    let (mut header, thresholds) = icons(XLSB);
    assert_eq!(header, [0, 0, 0, 0, 0x78, 0]);
    assert_eq!(thresholds.len(), 3);
    header[4] &= !0x78;
    for input in [XLS, XLSX] {
        let (actual, values) = icons(&binary(input));
        assert_eq!(actual, header);
        assert_eq!(values, thresholds);
    }
}

#[test]
fn reversed_icons_hide_values_and_preserve_strict_thresholds() {
    let mut xml = litchi_xlsx::Package::from_bytes(XLSX)
        .unwrap()
        .into_plain_opc();
    let sheet = xml
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let raw = std::str::from_utf8(sheet.blob())
        .unwrap()
        .replace(
            "<iconSet iconSet=",
            r#"<iconSet reverse="1" showValue="0" iconSet="#,
        )
        .replace(
            r#"<cfvo type="percent" val="33""#,
            r#"<cfvo gte="0" type="percent" val="33""#,
        );
    sheet.set_blob(raw.into_bytes());
    let xlsx = litchi_xlsx::Package::from_opc(xml)
        .unwrap()
        .to_bytes()
        .unwrap();
    let (header, values) = icons(&binary(&xlsx));
    assert_eq!(header, [0, 0, 0, 0, 6, 0]);
    assert_eq!(&values[1][12..20], &[1, 0, 0, 0, 0, 0, 0, 0]);

    use litchi_xls::sheet_features::{
        Area,
        edit::{Format, FormatRule, Threshold},
    };
    let mut edit = litchi_xls::Package::new()
        .unwrap()
        .edit_sheet_features()
        .unwrap();
    let rule = FormatRule::IconSet {
        set: 0,
        reverse: true,
        show_value: false,
        thresholds: [0., 33., 67.]
            .map(|n| Threshold {
                kind: 4,
                number: Some(n),
                formula: None,
            })
            .to_vec(),
    };
    edit.add_format(
        0,
        &Format {
            ranges: vec![Area::new(2, 3, 7, 3)],
            rule,
            style: Default::default(),
            stop_if_true: false,
        },
    )
    .unwrap();
    let xls = edit.commit().unwrap();
    let converted = binary(xls.patch().after());
    assert_eq!(icons(&converted).0, header);
    // The strict comparison, the order and the hidden value survive the way
    // back through both destinations.
    for target in [FileFormat::Xlsx, FileFormat::Xls] {
        let output = outbound(&converted, target);
        let (again, thresholds) = icons(&binary(&output));
        assert_eq!(again, header, "{target:?}");
        assert_eq!(thresholds, icons(&converted).1, "{target:?}");
    }
    let xls = convert(&binary(&xlsx), FileFormat::Xls, &Options::new()).unwrap();
    let (again, thresholds) = icons(&binary(&xls.output));
    assert_eq!((again, thresholds), (header, values));
}

fn outbound(input: &[u8], target: FileFormat) -> Vec<u8> {
    let result = convert(input, target, &Options::new()).unwrap();
    assert_eq!(
        result
            .report
            .findings_in(Category::ConditionalFormatting)
            .count(),
        0
    );
    result.output
}

/// Rules of the first worksheet, in priority order: type and stored icons.
fn rules(xlsb: &[u8]) -> Vec<(u32, cf::RuleType, bool)> {
    let package = litchi_xlsb::Package::from_bytes(xlsb).unwrap();
    let grid = package.workbook().unwrap().grid(0).unwrap().unwrap();
    let mut rules = grid
        .worksheet()
        .conditional_formattings()
        .iter()
        .flat_map(|group| &group.rules)
        .map(|rule| (rule.priority, rule.rule_type, rule.icon_set.is_some()))
        .collect::<Vec<_>>();
    rules.sort_by_key(|rule| rule.0);
    rules
}

fn number(value: &str) -> cf::Value {
    let mut value = cf::Value::new(1, Some(value.to_owned()));
    value.save_greater_than_or_equal = true;
    value
}

fn sheet_with(rules: Vec<cf::Rule>) -> Vec<u8> {
    let mut sheet = litchi_xlsb::builder::Worksheet::new("Sheet1");
    for rule in rules {
        let mut group = cf::Formatting::new(vec!["B2:B9".into()]);
        group.add_rule(rule);
        sheet.add_conditional_formatting(group);
    }
    let mut book = litchi_xlsb::builder::Builder::new();
    book.add_worksheet(sheet);
    book.build().unwrap().to_bytes().unwrap()
}

fn compared(priority: u32) -> cf::Rule {
    let mut rule = cf::Rule::new(cf::RuleType::CellIs, priority);
    rule.operator = Some(5);
    rule.parameter = 5;
    rule.formula_texts.push("7".into());
    rule
}

fn icon_rule(priority: u32) -> cf::Rule {
    let mut rule = cf::Rule::new(cf::RuleType::IconSet, priority);
    let values = ["0", "2.5", "5", "7", "9"].map(number).to_vec();
    rule.icon_set = Some(cf::IconSet::new(16, values));
    rule
}

#[test]
fn icon_sets_keep_their_place_between_other_rules() {
    use cf::RuleType::{CellIs, IconSet};
    let source = sheet_with(vec![compared(3), icon_rule(2), compared(1), icon_rule(4)]);
    for target in [FileFormat::Xlsx, FileFormat::Xls] {
        let order = rules(&binary(&outbound(&source, target)));
        assert_eq!(
            order,
            [
                (1, CellIs, false),
                (2, IconSet, true),
                (3, CellIs, false),
                (4, IconSet, true)
            ],
            "{target:?}"
        );
    }
}

#[test]
fn an_icon_set_without_a_counterpart_is_reported() {
    // BIFF8 has no numeric bound that comes from a cell.
    let mut rule = icon_rule(1);
    rule.icon_set.as_mut().unwrap().cfvos[2] = number("$A$1");
    let source = sheet_with(vec![rule, compared(2)]);
    let result = convert(&source, FileFormat::Xls, &Options::new()).unwrap();
    let lost: Vec<_> = result
        .report
        .findings_in(Category::ConditionalFormatting)
        .collect();
    assert_eq!(lost.len(), 1);
    assert_eq!(lost[0].severity, Severity::Dropped);
    assert_eq!(rules(&binary(&result.output)).len(), 1);

    let sheet = litchi_xlsx::Package::from_bytes(&outbound(&source, FileFormat::Xlsx))
        .unwrap()
        .into_plain_opc();
    let part = sheet
        .get_part(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    assert!(xml.contains(r#"<cfvo type="num" val="$A$1"/>"#), "{xml}");
}
