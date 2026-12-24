//! Conditional rules and differential formats in Excel binary workbooks.
#![cfg(feature = "sheet")]

use litchi_convert::{Category, FileFormat, Options, convert};
use std::path::Path;

#[test]
fn styled_comparisons_and_icons_keep_their_priorities() {
    for source in [
        "ooxml/xlsx/NewStyleConditionalFormattings.xlsx",
        "poi/test-data/spreadsheet/NewStyleConditionalFormattings.xls",
    ] {
        let file = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(source);
        let converted = convert(
            &std::fs::read(file).unwrap(),
            FileFormat::Xlsb,
            &Options::new(),
        )
        .unwrap();
        let book = litchi_xlsb::Package::from_bytes(&converted.output).unwrap();
        let reader = book.edit_conditional_formats().unwrap();
        let styles = reader.differential_formats().unwrap();
        let groups = reader.formats(0).unwrap();
        let at = |range: &str| &groups.iter().find(|g| g.ranges == [range]).unwrap().rules[0];
        let rule = at("D2:D17");
        assert_eq!(rule.formula_texts, ["10", "30"]);
        let style = &styles[rule.dxf_id.unwrap() as usize];
        assert!(style.font_color.is_some(), "{source}");
        if source.ends_with("xlsx") {
            assert_eq!(style.font_color, Some(0x9c0006));
            assert_eq!(style.fill, Some(0xffc7ce));
            assert!(at("H2:H17").priority < rule.priority);
        }
        let icons = at("H2:H17").icon_set.as_ref().unwrap();
        assert_eq!(icons.icon_set_type, 3);
        assert_eq!(
            icons
                .cfvos
                .iter()
                .map(|t| t.numeric_value)
                .collect::<Vec<_>>(),
            [0., 33., 67.]
        );
        assert!(converted.report.converted(Category::ConditionalFormatting) >= 15);
        assert!(
            converted
                .report
                .findings_in(Category::ConditionalFormatting)
                .next()
                .is_some()
        );
    }
}

#[test]
fn a_long_inline_list_keeps_every_choice() {
    let source = include_bytes!("../../../test-data/ooxml/xlsx/DataValidationListTooLong.xlsx");
    let converted = convert(source, FileFormat::Xlsb, &Options::new()).unwrap();
    let book = litchi_xlsb::Package::from_bytes(&converted.output).unwrap();
    let sheet = book.workbook().unwrap().worksheet(0).unwrap();
    let list = sheet.data_validations()[0].list_formula.as_deref().unwrap();
    assert_eq!(list, ["a"; 129].join(","));
    assert!(
        converted
            .report
            .findings_in(Category::DataValidation)
            .next()
            .is_none()
    );
}

#[test]
fn skipped_objects_keep_their_own_sheet_locations() {
    for (source, category, sheet) in [
        (
            "microsoft-office/excel/excel-pivot-controls.xlsx",
            Category::Charts,
            0,
        ),
        (
            "libreoffice-core/chart2/qa/extras/data/xlsx/tdf143127.xlsx",
            Category::Images,
            0,
        ),
        ("ooxml/xlsx/customxml.xlsx", Category::Hyperlinks, 0),
        (
            "poi/test-data/spreadsheet/50939.xls",
            Category::AutoFilters,
            0,
        ),
    ] {
        let file = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(source);
        let result = convert(
            &std::fs::read(file).unwrap(),
            FileFormat::Xlsb,
            &Options::new(),
        )
        .unwrap();
        assert!(
            result
                .report
                .findings_in(category)
                .any(|finding| finding.location == litchi_convert::Location::Sheet { sheet }),
            "{source}"
        );
    }
}
