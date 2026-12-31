//! Conditional rules and differential formats in Excel binary workbooks.
#![cfg(feature = "sheet")]

use litchi_convert::{Category, FileFormat, Options, convert};
use std::path::Path;

#[path = "xlsb/formula_groups.rs"]
mod formula_groups;
#[path = "xlsb/table_formulas.rs"]
mod table_formulas;

#[test]
fn table_losses_name_the_owning_tab_and_distinguish_cached_results() {
    use litchi_convert::{Location, Reason};
    let owners =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");
    let pivot =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-pivot-controls.xlsb");
    for (input, category, sheet, reason) in [
        (
            owners.as_slice(),
            Category::Formulas,
            0,
            Reason::CachedValueOnly,
        ),
        // A chart sheet precedes the worksheets in this workbook.
        (
            pivot.as_slice(),
            Category::WorksheetTables,
            2,
            Reason::NotYetSupported,
        ),
    ] {
        let result = convert(input, FileFormat::Xlsx, &Options::new()).unwrap();
        let mut sheets = result
            .report
            .findings_in(category)
            .filter(|f| matches!(f.location, Location::Sheet { .. }));
        let loss = sheets.next().unwrap();
        assert_eq!(loss.location, Location::Sheet { sheet });
        assert_eq!(loss.reason, reason);
        assert!(sheets.next().is_none());
    }
}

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

#[test]
fn extension_fills_survive_or_report_a_loss_without_removing_the_test() {
    for (name, color, count, rules) in [
        ("condFormat_cellis.xlsx", 0x92_D050, 1, 2),
        // Two of its rules look for a text.
        ("conditional_fmt_checkpriority.xlsx", 0x00_B050, 2, 4),
    ] {
        let input = std::fs::read(
            Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data/ooxml/xlsx")
                .join(name),
        )
        .unwrap();
        let result = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
        let package = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
        let edit = package.edit_conditional_formats().unwrap();
        let styles = edit.differential_formats().unwrap();
        let groups = edit.formats(0).unwrap();
        assert_eq!(groups.iter().flat_map(|g| &g.rules).count(), rules);
        assert_eq!(
            groups
                .iter()
                .flat_map(|g| &g.rules)
                .filter_map(|r| r.dxf_id)
                .filter(|id| styles[*id as usize].fill == Some(color))
                .count(),
            count,
            "{name}"
        );
        if count == 1 {
            assert!(
                result
                    .report
                    .findings_in(Category::ConditionalFormatting)
                    .any(|f| f.reason == litchi_convert::Reason::NotRepresentable)
            );
        }
    }
}

#[test]
fn capped_examples_still_count_all_sheet_losses() {
    let input =
        include_bytes!("../../../test-data/ooxml/xlsx/StructuredRefs-lots-with-lookups.xlsx");
    let result = convert(
        input,
        FileFormat::Xlsb,
        &Options::new().limits(litchi_convert::Limits::new().max_findings(1)),
    )
    .unwrap();
    assert_eq!(result.report.findings().len(), 1);
    assert!(result.report.omitted_findings() > 3000);
    let mut total = 0;
    let mut formulas = std::collections::BTreeSet::new();
    for (finding, count) in result.report.xlsb_warnings() {
        total += count;
        if finding.category == Category::Formulas
            && let litchi_convert::Location::Cell { sheet, .. } = finding.location
        {
            assert!(formulas.insert(sheet));
        }
    }
    assert!(formulas.len() >= 2);
    assert_eq!(total, 1 + result.report.omitted_findings());
}
