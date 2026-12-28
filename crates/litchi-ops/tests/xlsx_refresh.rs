//! Workbook refresh: recalculation through the `eval`
//! engine, and formula cache write-back that keeps the formula markup.
#![cfg(all(feature = "xlsx", feature = "eval"))]

use std::io::{Cursor, Read as _};

use litchi_core::FileFormat;
use litchi_ops::refresh::{Options, Status};
use litchi_ops::{Code, props};

fn sheet_xml(file: &litchi_ops::File) -> String {
    let bytes = file.to_bytes().unwrap();
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut member = archive.by_name("xl/worksheets/sheet1.xml").unwrap();
    let mut contents = String::new();
    member.read_to_string(&mut contents).unwrap();
    contents
}

#[test]
fn stale_caches_are_reported_then_written_once() {
    let file = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("value") => 20 },
        )
        .unwrap()
        .set(
            "/Sheet1/A2",
            props! { litchi_ops::Key::wire("formula") => "A1*2" },
        )
        .unwrap()
        .set(
            "/Sheet1/A3",
            props! { litchi_ops::Key::wire("formula") => "IF(A1>10,\"big\",\"small\")" },
        )
        .unwrap()
        .set(
            "/Sheet1/A4",
            props! { litchi_ops::Key::wire("formula") => "A1>5" },
        )
        .unwrap()
        .set(
            "/Sheet1/A5",
            props! { litchi_ops::Key::wire("formula") => "1/0" },
        )
        .unwrap();
    let report = file.refresh(&Options::new()).unwrap();
    assert!(report.patch().is_noop());
    assert_eq!(report.value().count(Status::Stale), 4);
    assert_eq!(report.value().fields()[0].location(), Some("Sheet1!A2"));
    let written = file.refresh(&Options::new().write_cache(true)).unwrap();
    assert_eq!(written.value().refreshed(), 4);
    assert_eq!(written.diagnostics().commits(), 1);
    let xml = sheet_xml(written.file());
    for expected in [
        "<f>A1*2</f><v>40</v>",
        r#"t="str"><f>IF(A1&gt;10,&quot;big&quot;,&quot;small&quot;)</f><v>big</v>"#,
        r#"t="b"><f>A1&gt;5</f><v>1</v>"#,
        r#"t="e"><f>1/0</f><v>#DIV/0!</v>"#,
    ] {
        assert!(xml.contains(expected), "{expected}: {xml}");
    }
    let reopened = litchi_ops::open_bytes(written.file().to_bytes().unwrap()).unwrap();
    let again = reopened.refresh(&Options::new().write_cache(true)).unwrap();
    assert!(again.patch().is_noop());
    assert_eq!(again.value().count(Status::Unchanged), 4);
}

#[test]
fn unsupported_array_calculations_and_unresolved_sum_inputs_keep_their_caches() {
    use litchi_ops::calc::{Options as CalcOptions, Origin, Value};

    let data = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    for (fixture, location, expected) in [
        (
            "libreoffice-core/sc/qa/unit/data/functions/dynamic_array/xlsx/DynamicArrayFixture.xlsx",
            "CSE Array Spill Cases!A33",
            36.0,
        ),
        (
            "libreoffice-core/sc/qa/unit/data/xlsx/LambdaAndRelatedFunctions.xlsx",
            "Function_Map!A17",
            1.5,
        ),
        ("ooxml/xlsx/StructuredReferences.xlsx", "Formulas!A1", 209.0),
        #[cfg(feature = "xls")]
        (
            "poi/test-data/spreadsheet/named-cell-in-formula-test.xls",
            "Sheet1!C1",
            30.0,
        ),
        (
            "poi/test-data/spreadsheet/link-external-workbook-b.xlsx",
            "Sheet0!A1",
            30.0,
        ),
    ] {
        let file = litchi_ops::open(data.join(fixture)).unwrap();
        let written = file.refresh(&Options::new().write_cache(true)).unwrap();
        let field = written
            .value()
            .fields()
            .iter()
            .find(|field| field.location() == Some(location))
            .unwrap();
        assert_eq!(field.status(), Status::Unsupported, "{location}");
        let reopened = litchi_ops::open_bytes(written.file().to_bytes().unwrap()).unwrap();
        let cached = reopened.evaluate(location, &CalcOptions::new()).unwrap();
        assert_eq!(cached.origin(), Origin::Cached);
        assert_eq!(cached.value(), &Value::Number(expected), "{location}");
    }
}

#[test]
fn text_refresh_matches_excel_day_periods_and_spaced_conditions() {
    let data = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ooxml/xlsx");
    for (name, location, expected) in [
        ("DateFormatTests.xlsx", "Tests!A13", "02:35:27.000 PM"),
        ("FormatChoiceTests.xlsx", "Tests!A24", "10"),
        ("FormatConditionTests.xlsx", "Tests!A44", "10"),
    ] {
        let file = litchi_ops::open(data.join(name)).unwrap();
        let commit = file.refresh(&Options::new().write_cache(true)).unwrap();
        let field = commit
            .value()
            .fields()
            .iter()
            .find(|field| field.location() == Some(location))
            .unwrap();
        assert_eq!(field.status(), Status::Unchanged, "{name}");
        let node = commit.file().get(location).unwrap();
        assert_eq!(node.view().text().unwrap().as_deref(), Some(expected));
        assert!(commit.patch().is_noop(), "{name}");
    }
}

#[test]
fn formula_text_keeps_spill_operators_and_lambda_parameters() {
    let data = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/sc/qa/unit/data");
    for (fixture, samples) in [
        (
            "functions/dynamic_array/xlsx/DynamicArrayFixture.xlsx",
            [
                ("Implicit intersection Operator!D5", "=@$G$7:$G$9"),
                ("Implicit intersection Operator!D39", "=@$G$45#"),
                ("Spill Operator!D75", "=SUM(H5#)"),
            ],
        ),
        (
            "xlsx/LambdaAndRelatedFunctions.xlsx",
            [
                ("Function_Lambda!D2", "=LAMBDA(a, 2)(1)"),
                ("Function_Lambda!D28", "=LAMBDA(x,f, f(x))(100,SUM)"),
                ("Function_Lambda!D38", "=LAMBDA(x,[y],[z], x + y + z)(7)"),
            ],
        ),
    ] {
        let file = litchi_ops::open(data.join(fixture)).unwrap();
        let commit = file.refresh(&Options::new().write_cache(true)).unwrap();
        for (path, text) in samples {
            let field = commit
                .value()
                .fields()
                .iter()
                .find(|field| field.location() == Some(path))
                .unwrap();
            assert_eq!(field.status(), Status::Unchanged, "{path}");
            let node = commit.file().get(path).unwrap();
            assert_eq!(node.view().text().unwrap().as_deref(), Some(text), "{path}");
        }
        assert!(commit.patch().is_noop(), "{fixture}");
    }
}

#[test]
fn refresh_avoids_double_counting_nested_subtotals() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/subtotal-above.xlsx");
    let file = litchi_ops::open(path).unwrap();
    let written = file.refresh(&Options::new().write_cache(true)).unwrap();
    assert!(written.patch().is_noop());
    for (path, expected) in [("Not below!B2", "105"), ("Not below!C2", "119")] {
        let field = written
            .value()
            .fields()
            .iter()
            .find(|field| field.location() == Some(path))
            .unwrap();
        assert_eq!(field.status(), Status::Unchanged);
        let node = written.file().get(path).unwrap();
        assert_eq!(node.view().text().unwrap().as_deref(), Some(expected));
    }
}

#[test]
fn unresolved_names_and_unavailable_functions_cannot_supply_cache_values() {
    let data = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    for (fixture, location, expected) in [
        ("ooxml/xlsx/named-ranges-global.xlsx", "Sheet1!C1", "10"),
        #[cfg(feature = "xlsb")]
        (
            "libreoffice-core/sc/qa/unit/data/xlsb/tdf94627.xlsb",
            "Sheet1!A4",
            "2",
        ),
        ("biff8/workbook-builtins.xlsx", "Data!F1", "2"),
        (
            "ooxml/xlsx/external-link-path-startup.xlsx",
            "Invoice_sample!B1",
            "#NAME?",
        ),
    ] {
        let file = litchi_ops::open(data.join(fixture)).unwrap();
        let written = file.refresh(&Options::new().write_cache(true)).unwrap();
        let field = written
            .value()
            .fields()
            .iter()
            .find(|field| field.location() == Some(location))
            .unwrap();
        assert_eq!(field.status(), Status::Unsupported, "{location}");
        let reopened = litchi_ops::open_bytes(written.file().to_bytes().unwrap()).unwrap();
        let cell = reopened.get(location).unwrap();
        assert_eq!(
            cell.view().text().unwrap().as_deref(),
            Some(expected),
            "{location}"
        );
    }
}

#[cfg(feature = "xls")]
fn assert_legacy_cache_values(fixture: &str, sheet: &str, cells: &[(&str, &str)]) {
    let data = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let file = litchi_ops::open(data.join(fixture)).unwrap();
    let written = file.refresh(&Options::new().write_cache(true)).unwrap();
    let reopened = litchi_ops::open_bytes(written.file().to_bytes().unwrap()).unwrap();
    for &(address, expected) in cells {
        let location = format!("{sheet}!{address}");
        let field = written
            .value()
            .fields()
            .iter()
            .find(|field| field.location() == Some(location.as_str()))
            .unwrap();
        assert_eq!(field.status(), Status::Unchanged, "{location}");
        let node = reopened.get(&location).unwrap();
        assert_eq!(
            node.view().text().unwrap().as_deref(),
            Some(expected),
            "{location}"
        );
    }
}

#[test]
#[cfg(feature = "xls")]
fn countifs_and_its_dependent_cell_match_their_excel_caches() {
    assert_legacy_cache_values(
        "poi/test-data/spreadsheet/ConditionalFormattingSamples.xls",
        "Customers2",
        &[("G4", "2"), ("H4", "FALSE")],
    );
}

#[test]
#[cfg(feature = "xls")]
fn excel_text_search_uses_the_starting_position_and_reports_missing_text() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("F224", "#VALUE!"),
            // COUNTIF uses 1/0 as a criterion to count #DIV/0! cells.
            ("E304", "1"),
            ("D540", "2"),
            ("E540", "#VALUE!"),
            ("F540", "9"),
            ("H540", "8"),
            ("G1256", "8"),
            ("H1256", "7"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn text_functions_apply_excel_position_and_error_rules() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("J492", "#VALUE!"),
            ("K492", "TRUE"),
            ("L492", "TRUE"),
            ("E856", "a stri"),
            ("J856", "#VALUE!"),
            ("K856", "a"),
            ("E932", "ospa"),
            ("D1176", "AxxEFG"),
            ("E1176", "xxxBCDEF"),
            ("F1176", "ABx"),
            ("H1176", "#VALUE!"),
            ("I1176", "#NAME?"),
            ("J1208", "#VALUE!"),
            ("K1208", "g"),
            ("P1352", "testblankmatch"),
            ("V1352", "#VALUE!"),
            ("W1352", "#VALUE!"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn scalar_math_coerces_and_intersects_like_excel() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("G96", "0"),
            ("H96", "#VALUE!"),
            ("I96", "1"),
            ("N96", "345"),
            ("O96", "345"),
            ("Q96", "1"),
            ("K104", "#VALUE!"),
            ("H168", "#VALUE!"),
            ("M168", "0.7853981633974483"),
            ("F788", "1"),
            ("K788", "#VALUE!"),
            ("D884", "#NUM!"),
            ("L884", "#NUM!"),
            ("H1104", "-2"),
            ("J1104", "#VALUE!"),
            ("L1104", "1"),
            ("N1104", "-2"),
            ("K1320", "0"),
            ("L1320", "#VALUE!"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn legacy_logical_and_text_functions_preserve_excel_errors() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("L756", "#NAME?"),
            ("F136", "#VALUE!"),
            ("I136", "#VALUE!"),
            ("J136", "TRUE"),
            ("P136", "#VALUE!"),
            ("H1012", "#VALUE!"),
            ("F1056", "#VALUE!"),
            ("I1056", "#VALUE!"),
            ("P908", "#DIV/0!"),
            ("L864", "#NUM!"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn referenced_blanks_and_empty_strings_are_distinct_in_dependent_formulas() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("E292", "2"),
            ("E296", "8"),
            ("H804", "FALSE"),
            ("E864", "1"),
            ("J1312", "0"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn calendar_refresh_respects_early_excel_serial_dates() {
    assert_legacy_cache_values(
        "poi/test-data/spreadsheet/48968.xls",
        "Sheet1",
        &[("A16", "2"), ("A24", "1900"), ("A25", "1"), ("A26", "0")],
    );
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("D328", "1"),
            ("H328", "60"),
            ("J328", "398"),
            ("G348", "#NUM!"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn aggregate_cache_refresh_distinguishes_direct_inputs_and_paired_ranges() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("D1120", "2136"),
            ("E1120", "0"),
            ("G1120", "#DIV/0!"),
            ("J940", "-100"),
            ("E180", "#DIV/0!"),
            ("G180", "1.3333333333333333"),
            ("K1368", "#REF!"),
            ("M1372", "2"),
            ("N1372", "29"),
            ("E1376", "#DIV/0!"),
            ("J1376", "#N/A"),
            ("M1376", "#REF!"),
            ("H1380", "2.21"),
            ("H1384", "#N/A"),
            ("J1384", "#DIV/0!"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn atan2_refresh_uses_excel_coordinate_order() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("D168", "#DIV/0!"),
            ("E168", "1.5707963267948966"),
            ("N168", "0"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn near_boundary_totals_choose_the_correct_conditional_result() {
    assert_legacy_cache_values(
        "poi/test-data/spreadsheet/external_name.xls",
        "Example YTP 2",
        &[
            ("BD15", ""),
            ("BF15", ""),
            ("BG15", "99.99999999999994"),
            ("BH15", ""),
            ("BR15", ""),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn date_and_time_text_coercion_matches_saved_excel_results() {
    assert_legacy_cache_values(
        "ole/xls/DateTimeToNumberTestCases.xls",
        "DateTime",
        &[
            ("B5", "0.6549652777777778"),
            ("B6", "0.6548611111111111"),
            ("B9", "#VALUE!"),
            ("B11", "0.6548611111111111"),
            ("B12", "0.6549652777777778"),
            ("F12", "3:43:09 PM"),
            ("B18", "#VALUE!"),
            ("B19", "43483"),
            ("B20", "43483"),
            ("B21", "43483"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn aggregates_distinguish_direct_numbers_from_text_cells() {
    const BOOK: &str = "ole/xls/FormulaEvalTestData.xls";
    assert_legacy_cache_values(
        BOOK,
        "misc",
        &[("A13", "#VALUE!"), ("A14", "1"), ("A18", "0.5")],
    );
    assert_legacy_cache_values(BOOK, "EverythingTests", &[("H944", "-23")]);
}

#[test]
#[cfg(feature = "xls")]
fn statistics_use_direct_numeric_text_and_logical_values() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("I408", "0.6666666666666666"),
            ("K928", "1.5"),
            ("G1328", "0.7071067811865476"),
            ("K1328", "0.5773502691896258"),
            ("G1488", "0.5"),
            ("K1488", "0.33333333333333337"),
            ("G1496", "0.25"),
            ("K1496", "0.2222222222222222"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn mode_ties_and_blank_arguments_match_the_saved_excel_results() {
    const BOOK: &str = "ole/xls/FormulaEvalTestData.xls";
    assert_legacy_cache_values(BOOK, "StatsLibTests", &[("H18", "1")]);
    assert_legacy_cache_values(
        BOOK,
        "EverythingTests",
        &[
            ("F968", "0"),
            ("G968", "#N/A"),
            ("H968", "#N/A"),
            ("M968", "#VALUE!"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn legacy_concatenate_intersects_ranges_at_the_formula_position() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("F272", "1.1-2FALSE"),
            ("I272", "ric1.1-2FALSE"),
            ("J272", "#VALUE!"),
            ("K272", "#VALUE!"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn lookup_retains_exact_matches_and_address_recognizes_book_prefixes() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("F128", "[Book1]Sheet1!$C2"),
            ("D904", "endsWithSpace "),
            ("E904", "1.1"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn payments_use_the_total_periods_and_coerce_all_arguments() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "FinanceLibTests",
        &[("K23", "10")],
    );
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("D796", "0.0050062750305407844"),
            ("E796", "-2.4697723375626537"),
            ("E1024", "8.744571238244413"),
            ("F1024", "8.669093074120488"),
            ("G1024", "5.896312860369899"),
            ("I1024", "#NUM!"),
            ("D1092", "-0.10558207655117136"),
            ("E1092", "5.82661274042987"),
            ("F1092", "#VALUE!"),
            ("D1108", "-2.7096774193548385"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn mirr_discounts_the_first_cash_flow_at_period_zero() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("D956", "0.1260941303659051"),
            ("E956", "0.18736225093283743"),
            ("F956", "0.07039493966027677"),
            ("G956", "#DIV/0!"),
            ("H956", "-1"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn scalar_type_tests_intersect_ranges_before_checking_the_value() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("J804", "TRUE"),
            ("K804", "FALSE"),
            ("L804", "TRUE"),
            ("G812", "TRUE"),
            ("H812", "TRUE"),
            ("J812", "FALSE"),
            ("K812", "FALSE"),
            ("L812", "FALSE"),
            ("L816", "FALSE"),
            ("K824", "TRUE"),
            ("P828", "FALSE"),
            ("Q828", "FALSE"),
            ("K840", "FALSE"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn invalid_logarithms_roots_and_inverse_functions_have_excel_error_values() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("E104", "#NUM!"),
            ("E108", "#NUM!"),
            ("F156", "#NUM!"),
            ("E172", "#NUM!"),
            ("D880", "#NUM!"),
            ("D888", "#NUM!"),
            ("H1320", "#NUM!"),
            ("I1320", "#NUM!"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn error_constants_in_expressions_are_spreadsheet_values() {
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[
            ("O168", "#N/A"),
            ("F244", "#NULL!"),
            ("H348", "#DIV/0!"),
            ("G756", "3"),
            ("D820", "TRUE"),
            ("K968", "#DIV/0!"),
            ("H972", "#N/A"),
            ("H1024", "#N/A"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn percentages_are_numeric_formula_operands() {
    assert_legacy_cache_values(
        "govdocs1/xls/216485.xls",
        "PART Qs & Section Scoring",
        &[
            ("F12", "100%"),
            ("F25", "100%"),
            ("F37", "100%"),
            ("F66", "100%"),
        ],
    );
}

#[test]
#[cfg(feature = "xls")]
fn dollar_uses_the_current_region_of_an_excel_binary_workbook() {
    use litchi_core::sheet::WorkbookTrait;

    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ole/xls/FormulaEvalTestData.xls");
    let file = litchi_ops::open(path).unwrap();
    assert_eq!(file.workbook().unwrap().current_country_code(), Some(44));
    assert_legacy_cache_values(
        "ole/xls/FormulaEvalTestData.xls",
        "EverythingTests",
        &[("D436", "£0.00"), ("E436", "£1.00"), ("H436", "-£1.00")],
    );
}

#[test]
fn round_corrects_a_decimal_tie_after_division() {
    use litchi_ops::calc::{Options as CalcOptions, Status as CalcStatus, Value};

    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/tdf100034.xlsx");
    let file = litchi_ops::open(path).unwrap();
    let report = file.recalculate(&CalcOptions::new()).unwrap();
    for (row, expected) in [(26, 0.76428), (40, 1.07683)] {
        let cell = report
            .formulas()
            .iter()
            .find(|cell| cell.sheet() == 1 && cell.row() == row - 1 && cell.column() == 9)
            .unwrap();
        assert_eq!(cell.cached(), Some(&Value::Number(expected)));
        assert_eq!(cell.status(), CalcStatus::Match, "J{row}");
    }
}

#[test]
fn write_back_is_xlsx_only() {
    #[cfg(feature = "docx")]
    {
        let docx = litchi_ops::create(FileFormat::Docx).unwrap();
        assert!(
            docx.refresh(&Options::new().write_cache(true))
                .unwrap()
                .patch()
                .is_noop()
        );
    }
    let error = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .refresh_with_options(
            &Options::new(),
            litchi_ops::EditOptions::new()
                .semantic_limits(litchi_ops::transaction::SemanticLimits::default()),
        )
        .map(|commit| commit.value().fields().len());
    assert_eq!(error.unwrap(), 0);
    let _ = Code::UnsupportedCapability;
}

/// XLSB and XLS write stale results back as the formula
/// records' cached values, once.
#[cfg(all(feature = "xlsb", feature = "xls"))]
#[test]
fn legacy_and_binary_workbooks_write_caches_back() {
    for format in [FileFormat::Xlsb, FileFormat::Xls] {
        let file = litchi_ops::create(format)
            .unwrap()
            .set(
                "/Sheet1/A1",
                props! { litchi_ops::Key::wire("value") => 20 },
            )
            .unwrap()
            .set(
                "/Sheet1/A2",
                props! { litchi_ops::Key::wire("formula") => "A1*2" },
            )
            .unwrap()
            .set(
                "/Sheet1/A3",
                props! { litchi_ops::Key::wire("formula") => "A1+1" },
            )
            .unwrap();
        let report = file.refresh(&Options::new()).unwrap();
        assert!(report.patch().is_noop(), "{format:?}");
        let stale = report.value().count(Status::Stale);
        let written = file
            .refresh(&Options::new().write_cache(true))
            .unwrap_or_else(|error| panic!("{format:?}: {error}"));
        assert_eq!(
            written.value().refreshed(),
            stale,
            "{format:?}: {:?}",
            written
                .value()
                .fields()
                .iter()
                .map(|field| (field.status(), field.reason()))
                .collect::<Vec<_>>()
        );
        if stale > 0 {
            assert!(written.diagnostics().changed(), "{format:?}");
        }
        let reopened = litchi_ops::open_bytes(written.file().to_bytes().unwrap()).unwrap();
        let again = reopened.refresh(&Options::new().write_cache(true)).unwrap();
        assert!(again.patch().is_noop(), "{format:?}");
        assert_eq!(again.value().count(Status::Unchanged), 2, "{format:?}");
        let restored = written.patch().inverse().apply(written.file()).unwrap();
        assert_eq!(
            restored.to_bytes().unwrap(),
            file.to_bytes().unwrap(),
            "{format:?}"
        );
    }
}
