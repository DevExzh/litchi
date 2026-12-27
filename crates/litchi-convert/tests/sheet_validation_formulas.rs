//! Validations calculate in XLS as they do in XLSX.
#![cfg(feature = "sheet")]

use litchi_convert::{FileFormat, Options, convert};
use litchi_xlsx::authoring::{self as x, CompareOp, DvKind};

/// `SUM(IF($A$1:$A$5>2,$B$1:$B$5))=120`: one value of A1:A5 at a time.
const CUSTOM: &[u8] = &[
    0x45, 0, 0, 4, 0, 0, 0, 0, 0, 0x1e, 2, 0, 0x0d, 0x19, 0x02, 13, 0, // A1:A5>2
    0x25, 0, 0, 4, 0, 1, 0, 1, 0, 0x19, 0x08, 3, 0, // B1:B5
    0x22, 2, 1, 0, 0x42, 1, 4, 0, 0x1e, 120, 0, 0x0b,
];
/// `MATCH(3,$A$1:$A$5*1,0)`
const BOUND: &[u8] = &[
    0x1e, 3, 0, 0x45, 0, 0, 4, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0x05, 0x1e, 0, 0, 0x42, 3, 64, 0,
];
/// `IF(SUM($A$1:$A$5*1)>3,$B$1:$B$5,$A$1:$A$5)`: a reference in the end.
const LIST: &[u8] = &[
    0x45, 0, 0, 4, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0x05, 0x42, 1, 4, 0, 0x1e, 3, 0, 0x0d, 0x19, 0x02,
    13, 0, 0x25, 0, 0, 4, 0, 1, 0, 1, 0, 0x19, 0x08, 16, 0, // B1:B5
    0x25, 0, 0, 4, 0, 0, 0, 0, 0, 0x19, 0x08, 3, 0, 0x22, 3, 1, 0,
];

#[test]
fn a_validation_converted_to_xls_calculates_like_a_cell() {
    let parse = |formula| litchi_sheet::formula::text::parse(formula).unwrap();
    let custom = "SUM(IF($A$1:$A$5>2,$B$1:$B$5))=120";
    let bound = "MATCH(3,$A$1:$A$5*1,0)";
    let list = "IF(SUM($A$1:$A$5*1)>3,$B$1:$B$5,$A$1:$A$5)";
    for (kind, formula, second, tokens) in [
        (DvKind::Custom, custom, None, CUSTOM),
        (DvKind::List, list, None, LIST),
        (DvKind::Whole, bound, Some(bound), BOUND),
        (DvKind::Decimal, bound, Some(bound), BOUND),
        (DvKind::Date, bound, Some(bound), BOUND),
        (DvKind::Time, bound, Some(bound), BOUND),
        (DvKind::TextLength, bound, Some(bound), BOUND),
    ] {
        let mut sheet = x::Sheet::new("Data");
        sheet.validations.push(x::Validation {
            ranges: vec![x::Range {
                first_row: 0,
                first_column: 3,
                last_row: 0,
                last_column: 3,
            }],
            kind,
            operator: CompareOp::Between,
            formula1: Some(parse(formula)),
            formula2: second.map(parse),
            ..x::Validation::default()
        });
        let mut book = x::Workbook::default();
        book.sheets.push(sheet);
        let source = x::write(&book, &x::Options::default()).unwrap();
        let xls = convert(&source, FileFormat::Xls, &Options::new())
            .unwrap()
            .output;
        let found = xls
            .windows(tokens.len())
            .filter(|window| *window == tokens)
            .count();
        assert_eq!(found, 1 + usize::from(second.is_some()), "{kind:?}");
    }
}

#[test]
fn binary_conversion_omits_only_the_rules_with_unencodable_operands() {
    use litchi_convert::{Category, OnLoss, Reason};
    // A source file from another producer can contain an invalid rule.
    let mut book = x::Workbook::default();
    book.sheets.push(x::Sheet::new("Data"));
    let source = x::write(&book, &x::Options::default()).unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&source, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
    let xml = xml.replace("</worksheet>", r#"
        <conditionalFormatting sqref="C1:C5">
          <cfRule type="cellIs" operator="between" priority="1"><formula>1</formula><formula>(A1,B1)</formula></cfRule>
          <cfRule type="expression" priority="2"><formula>SUM(A1,B1)&gt;0</formula></cfRule>
        </conditionalFormatting>
        <dataValidations count="2">
          <dataValidation type="whole" sqref="D1"><formula1>1</formula1><formula2>A1:B2 B1:B3</formula2></dataValidation>
          <dataValidation type="list" sqref="D2"><formula1>"A1,B1"</formula1></dataValidation>
        </dataValidations></worksheet>"#);
    package
        .replace_part_payloads(vec![(uri, xml.into_bytes())])
        .unwrap();
    let mut input = Vec::new();
    package.write_to(&mut input).unwrap();
    for target in [FileFormat::Xls, FileFormat::Xlsb] {
        let converted = convert(&input, target, &Options::new()).unwrap();
        for category in [Category::DataValidation, Category::ConditionalFormatting] {
            assert!(
                converted
                    .report
                    .findings_in(category)
                    .any(|finding| finding.reason == Reason::FormulaNotTranslatable)
            );
        }
        let back = convert(&converted.output, FileFormat::Xlsx, &Options::new()).unwrap();
        let xlsx = litchi_xlsx::Package::from_bytes(&back.output).unwrap();
        let formats = xlsx.edit_conditional_formats().unwrap().formats(0).unwrap();
        assert_eq!(formats.len(), 1);
        assert_eq!(formats[0].rules.len(), 1);
        assert!(formats[0].rules[0].formulas[0].contains("SUM("));
        let validations = xlsx
            .edit_data_validations()
            .unwrap()
            .validations(0)
            .unwrap();
        assert_eq!(validations.len(), 1);
        assert_eq!(validations[0].validations().len(), 1);
        assert_eq!(
            validations[0].validations()[0].validation_type(),
            litchi_xlsx::data_validation::ValidationType::List
        );
        assert!(convert(&input, target, &Options::new().on_loss(OnLoss::Fail)).is_err());
    }
}

#[test]
fn a_reference_argument_valid_in_xlsb_is_a_named_loss_in_xlsx() {
    use litchi_convert::{Category, Location, Reason};
    use litchi_xlsb::data_validation::Validation;

    let mut edit = litchi_xlsb::Package::new()
        .unwrap()
        .edit_data_validations()
        .unwrap();
    let mut test = Validation::new(7, "C1".to_owned());
    test.formula1 = Some("SUM((A1,B1))>0".to_owned());
    edit.add(0, test).unwrap();
    let input = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let result = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings_in(Category::DataValidation)
            .any(|finding| finding.reason == Reason::FormulaNotTranslatable
                && finding.location == Location::SheetObject { sheet: 0, index: 0 })
    );
    let book = litchi_xlsx::Package::from_bytes(&result.output).unwrap();
    assert!(
        book.edit_data_validations()
            .unwrap()
            .validations(0)
            .unwrap()
            .is_empty()
    );
}
