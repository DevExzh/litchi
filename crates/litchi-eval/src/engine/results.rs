//! Results saved by Excel with blanks, empty strings and numbers stored as text.

use litchi_core::sheet::CellValue::{self, Bool, Empty, Float, Int};

use super::{evaluate_expression, test_helpers::TestEngine};
use crate::parser::parse_expression;

mod numeric_text;

fn text(s: &str) -> CellValue {
    CellValue::String(s.into())
}

fn error(s: &str) -> CellValue {
    CellValue::Error(s.into())
}

fn mixed() -> TestEngine {
    let book = TestEngine::new();
    book.add_range(
        "Data",
        1,
        1,
        10,
        1,
        vec![
            Int(5),
            text("x"),
            Bool(true),
            Empty,
            text("12"),
            Int(-3),
            text(""),
            Int(0),
            Float(2.5),
            Int(5),
        ],
    );
    book.add_range("Data", 1, 2, 10, 1, (1..=10).map(Int).collect());
    book
}

fn check(book: &TestEngine, cases: &[(&str, CellValue)]) {
    for (formula, expected) in cases {
        let expr = parse_expression("Data", formula).unwrap();
        let value = evaluate_expression(book.ctx(), "Data", &expr).unwrap();
        match (&value, expected) {
            (Float(a), Float(b)) => assert!((a - b).abs() < 1e-10, "{formula}: {value:?}"),
            _ => assert_eq!(&value, expected, "{formula}"),
        }
    }
}

#[test]
fn conditional_aggregates_distinguish_blank_cells_and_empty_text() {
    let book = mixed();
    check(
        &book,
        &[
            (r#"COUNTIF(A1:A10,"")"#, Int(2)),
            (r#"COUNTIF(A1:A10,"=")"#, Int(1)),
            (r#"COUNTIF(A1:A10,"<>")"#, Int(9)),
            (r#"COUNTIF(A1:A10," ")"#, Int(0)),
            (r#"COUNTIF(A1:A10,A4)"#, Int(1)),
            (r#"SUMIF(A1:A10,A4,B1:B10)"#, Float(8.0)),
            (r#"SUMIFS(B1:B10,A1:A10,A5)"#, Float(5.0)),
            (r#"COUNTIFS(A1:A10,"<>5",B1:B10,">2")"#, Int(7)),
            (r#"SUMIF(A1:A10,"<b",B1:B10)"#, Float(12.0)),
            (r#"AVERAGEIF(A1:A10,"<>5",B1:B10)"#, Float(5.5)),
            (r#"AVERAGEIFS(B1:B10,A1:A10,"<>5")"#, Float(5.5)),
            (r#"AVERAGEIF(A1:A10,">100")"#, error("#DIV/0!")),
        ],
    );
}

#[test]
fn comparisons_keep_cell_types_and_parse_numeric_text_only_for_equality() {
    let book = TestEngine::new();
    book.add_range(
        "Data",
        1,
        1,
        14,
        1,
        vec![
            Int(5),
            text("05"),
            Bool(true),
            text("TRUE"),
            Bool(false),
            error("#N/A"),
            text("#N/A"),
            error("#DIV/0!"),
            Int(43831),
            text("2020-01-01"),
            text("1/1/2020"),
            text("a*b"),
            text("A~b"),
            text(" "),
        ],
    );
    check(
        &book,
        &[
            (r#"COUNTIF(A1:A14,"=5")"#, Int(2)),
            (r#"COUNTIF(A1:A14,"<>5")"#, Int(13)),
            (r#"COUNTIF(A1:A14,"<=5")"#, Int(1)),
            (r#"COUNTIF(A1:A14,"<TRUE")"#, Int(1)),
            (r#"COUNTIF(A1:A14,"TRUE")"#, Int(1)),
            (r##"COUNTIF(A1:A14,"#N/A")"##, Int(1)),
            (r#"COUNTIF(A1:A14,"<#N/A")"#, Int(1)),
            (r#"COUNTIF(A1:A14,"<>#N/A")"#, Int(13)),
            (r#"COUNTIF(A1:A14,">=#DIV/0!")"#, Int(2)),
            (r##"COUNTIF(A1:A14,"#N/*")"##, Int(1)),
            (r#"COUNTIF(A1:A14,1/0)"#, Int(1)),
            (r#"COUNTIF(A1:A14,"1/1/2020")"#, Int(3)),
            (r#"COUNTIF(A1:A14,">=2020-01-01")"#, Int(1)),
            (r#"COUNTIF(A1:A14,"a~~b")"#, Int(0)),
            (r#"COUNTIF(A1:A14,"A~*b")"#, Int(1)),
            (r#"COUNTIF(A1:A14,"a?b")"#, Int(2)),
            (r#"COUNTIF(A1:A14," ")"#, Int(1)),
            (r##"SUMIF(A1:A14,"#N/A")"##, error("#N/A")),
            (r#"SUMIFS(A1:A14,A1:A14,"<>5")"#, error("#N/A")),
        ],
    );
}

#[test]
fn legacy_lookups_coerce_the_key_and_propagate_expression_errors() {
    let book = mixed();
    book.set_cell("Data", 1, 4, error("#N/A"));
    book.add_range(
        "Data",
        1,
        3,
        10,
        1,
        vec![
            text("Apple"),
            text("apple"),
            text("b*"),
            text("bat"),
            Empty,
            text("10"),
            text(">3"),
            text(""),
            text("~x"),
            text("b"),
        ],
    );
    check(
        &book,
        &[
            ("MATCH(A4,A1:A10,0)", Int(8)),
            ("MATCH(A4,C1:C10,0)", error("#N/A")),
            ("MATCH(4,B1:B10,-1)", error("#N/A")),
            ("MATCH(1,B1:B10,-1)", Int(1)),
            ("MATCH(1,B1:B10,2)", Int(1)),
            ("MATCH(1,B1:B10,D1)", error("#REF!")),
            ("MATCH(1,B1:B10,#N/A)", error("#N/A")),
            ("VLOOKUP(5,A1:B10,D1,FALSE)", error("#REF!")),
            ("VLOOKUP(99,A1:B10,0,FALSE)", error("#N/A")),
            ("VLOOKUP(5,A1:B10,1/0,FALSE)", error("#DIV/0!")),
            ("VLOOKUP(A4,A1:B10,2,TRUE)", Int(8)),
            ("VLOOKUP(A4,A1:B10,2,FALSE)", Int(8)),
            (r#"VLOOKUP("~~x",A1:B10,2,TRUE)"#, error("#N/A")),
            (r#"LOOKUP("bb",C1:C10)"#, text("b")),
            ("LOOKUP(2,1/0,B1:B3)", error("#DIV/0!")),
            (r#"LOOKUP(2,1/(#REF!="a"),B1:B3)"#, error("#REF!")),
            ("HLOOKUP(1/0,A1:C2,0,FALSE)", error("#DIV/0!")),
            ("VLOOKUP(1/0,A1:B10,0,TRUE)", error("#DIV/0!")),
        ],
    );
}

#[test]
fn statistical_functions_use_numeric_pairs_and_sample_deviation() {
    let book = mixed();
    check(
        &book,
        &[
            ("HARMEAN(A3:A4)", error("#N/A")),
            ("PERCENTRANK(B1:B10,7)", Float(0.666)),
            ("ZTEST(B1:B10,5)", Float(0.3007540672202949)),
            ("ZTEST(A1:A10,1)", Float(0.27898812661229005)),
            ("ZTEST(A1:A1,1,2)", error("#DIV/0!")),
            ("ZTEST(A4:A4,1)", error("#N/A")),
            ("ZTEST(B1:B10,1,1/0)", error("#DIV/0!")),
            ("TTEST(A1:A10,B1:B10,1,1)", Float(0.05143777296286506)),
        ],
    );
}

#[test]
fn scalar_and_reference_arguments_keep_their_own_coercion_rules() {
    let book = mixed();
    book.set_current_position("Data", 20, 3);
    check(
        &book,
        &[
            ("VALUE(A4)", Int(0)),
            ("VALUE(A7)", error("#VALUE!")),
            ("TYPE(A1:A10)", Int(16)),
            ("SUMPRODUCT(A4)", error("#VALUE!")),
            (r#"TEXT(A3,"0.00")"#, text("TRUE")),
            (r#"TEXT(A5,"0.00")"#, text("12.00")),
            (r#"COUNT(A1:A10,"5",TRUE,"z")"#, Int(7)),
            ("COUNT(A3,A5)", Int(0)),
            (r#""~~x"<"a""#, Bool(true)),
        ],
    );
    let info = parse_expression("Data", r#"INFO("numfile")"#).unwrap();
    assert_eq!(
        evaluate_expression(book.ctx(), "Data", &info),
        Err(crate::UNSUPPORTED_FORMULA)
    );
}

#[test]
fn lcm_validates_types_and_distinguishes_ranges_from_single_arguments() {
    let book = mixed();
    check(
        &book,
        &[
            ("LCM(B1:B3,A4)", Int(6)),
            ("LCM(A4)", error("#VALUE!")),
            ("LCM(A3:A4)", error("#VALUE!")),
            ("LCM(A4:A5)", Int(0)),
            ("LCM(A5,5)", Int(60)),
            ("LCM(A6,A7)", error("#VALUE!")),
            ("LCM(A6)", error("#NUM!")),
            ("LCM(A9)", Int(2)),
            ("LCM(1/0)", error("#DIV/0!")),
        ],
    );
}

#[test]
fn numeric_series_skip_blanks_and_reject_text_and_logical_cells() {
    let book = mixed();
    book.add_range(
        "Data",
        1,
        3,
        3,
        1,
        vec![Int(43831), Float(43862.75), Float(0.00001)],
    );
    check(
        &book,
        &[
            ("SERIESSUM(2,0,1,A1:A2)", error("#VALUE!")),
            ("FVSCHEDULE(1,A3:A4)", error("#VALUE!")),
            ("SERIESSUM(2,0,1,A4)", Float(0.0)),
            ("FVSCHEDULE(1,A4)", Float(1.0)),
            ("SERIESSUM(2,0,1,A5)", Float(12.0)),
            ("XNPV(0.1,B1:B3,C1:C3)", error("#NUM!")),
            ("MROUND(100,7)", Int(98)),
        ],
    );
}

#[test]
fn mround_uses_an_absolute_tolerance_at_decimal_halves() {
    for (value, expected) in [
        (0.15, 0.2),
        (0.35, 0.4),
        (0.95, 1.0),
        (1.15, 1.2),
        (1.45, 1.5),
        (1.65, 1.7),
        (2.05, 2.1),
        (2.15, 2.2),
        (2.55, 2.6),
        (2.65, 2.7),
        (3.05, 3.1),
        (3.15, 3.2),
        (3.55, 3.5),
        (6.05, 6.0),
    ] {
        for sign in [-1.0, 1.0] {
            let formula = format!("MROUND({},{})", sign * value, sign * 0.1);
            let expr = parse_expression("Data", &formula).unwrap();
            let result = evaluate_expression(TestEngine::new().ctx(), "Data", &expr).unwrap();
            let number = super::to_number(&result).unwrap();
            assert!(
                (number - sign * expected).abs() < 1e-14,
                "{formula} gave {number}"
            );
        }
    }
}

#[test]
fn ttest_rejects_small_samples_and_keeps_errors() {
    let book = mixed();
    book.set_cell("Data", 2, 3, error("#N/A"));
    book.set_cell("Data", 1, 3, Int(2));
    book.set_cell("Data", 3, 3, Int(5));
    check(
        &book,
        &[
            ("TTEST(B1,B1:B3,2,2)", error("#DIV/0!")),
            ("T.TEST(B1:B3,B1,2,3)", error("#DIV/0!")),
            ("TTEST(C1:C3,B1:B3,2,1)", error("#N/A")),
            ("T.TEST(B1:B3,C1:C3,2,2)", error("#N/A")),
            ("TTEST(C1:C3,B1:B3,1,3)", error("#N/A")),
        ],
    );
}

#[tokio::test]
async fn type_distinguishes_array_ranges_and_scalar_intersections() {
    let formula = |reference: &str, is_array| CellValue::Formula {
        formula: format!("TYPE({reference})"),
        is_array,
        array_range: None,
        cached_value: None,
    };
    let book = crate::evaluator_tests::Book {
        names: vec!["Data".to_owned()],
        cells: [
            ((1, 1), text("x")),
            ((1, 2), formula("A1:A3", true)),
            ((1, 3), formula("A1:A3", false)),
            ((1, 4), formula("A1:A1", true)),
            ((1, 5), formula("A1:B3", true)),
            ((1, 6), formula("Numbers", true)),
        ]
        .into(),
    };
    let mut eval = crate::FormulaEvaluator::new(&book).with_scalar_results();
    eval.define_name_local("Data", "Numbers", "Data!A1:A3");
    for (column, expected) in [(2, 64), (3, 2), (4, 2), (5, 64), (6, 64)] {
        assert_eq!(
            eval.evaluate_cell("Data", 1, column).await,
            Ok(Int(expected)),
            "column {column}"
        );
    }
}

#[test]
fn conditional_aggregates_compare_fifteen_significant_digits() {
    let book = mixed();
    book.add_range(
        "Data",
        1,
        3,
        4,
        1,
        vec![
            Float(0.1 + 0.2),
            Float(0.3),
            Float(0.30000000000000004),
            text("0.30000000000000004"),
        ],
    );
    check(
        &book,
        &[
            ("COUNTIF(C1:C3,0.3)", Int(3)),
            ("COUNTIF(C1:C4,0.3)", Int(4)),
            (r#"COUNTIF(C1:C3,">0.3")"#, Int(0)),
            (r#"COUNTIF(C1:C3,"<>0.3")"#, Int(0)),
            (r#"COUNTIFS(C1:C3,"<=0.3")"#, Int(3)),
            ("SUMIF(C1:C3,0.3,B1:B3)", Float(6.0)),
            ("MATCH(0.3,C1:C3,0)", Int(2)),
        ],
    );
}

#[test]
fn text_delimiter_offsets_refer_to_the_original_utf8() {
    check(
        &mixed(),
        &[
            (r#"TEXTBEFORE("K:x",":",1,1)"#, text("K")),
            (r#"TEXTAFTER("K:x",":",1,1)"#, text("x")),
            (r#"TEXTAFTER("aKx","k",1,1)"#, error("#N/A")),
            (r#"TEXTBEFORE("İ:x",":",1,1)"#, text("İ")),
            (r#"TEXTAFTER("İ:x",":",1,1)"#, text("x")),
            (r#"TEXTBEFORE("ſ:x",":",1,1)"#, text("ſ")),
            (r#"TEXTAFTER("ſ:x",":",1,1)"#, text("x")),
        ],
    );
}

#[test]
fn excel_numeric_text_is_shared_across_scalar_and_range_functions() {
    for (input, number) in [
        ("(5)", -5.),
        ("1 1/2", 1.5),
        ("-1 1/2", -1.5),
        ("(1 1/2)", -1.5),
        ("1,234.5E2", 123450.),
        ("5e2%", 5.),
        ("%5", 0.05),
        ("$-5", -5.),
        ("($1,234.5)", -1234.5),
        ("$(5)", -5.),
        ("$ 5", 5.),
        ("50%", 0.5),
        ("1/2/2024", 45293.),
        ("12:30", 12.5 / 24.),
    ] {
        let book = TestEngine::new();
        book.set_cell("Data", 1, 1, text(input));
        book.set_cell("Data", 2, 1, Float(number));
        check(
            &book,
            &[
                ("VALUE(A1)", Float(number)),
                ("A1+0", Float(number)),
                ("COUNTIF(A1:A2,A1)", Int(2)),
            ],
        );
    }
    check(
        &mixed(),
        &[
            (r#"COUNTIF(B1:B10,">1 1/2")"#, Int(9)),
            (r#"LCM("1 1/2",4)"#, Int(4)),
            (r#"COUNT("(5)","1 1/2")"#, Int(2)),
            (r#"FVSCHEDULE(2,"1 1/2")"#, Float(5.0)),
            (r#"SERIESSUM(2,0,1,"(5)")"#, Float(-5.0)),
            (r#"TEXT("(5)","0.0")"#, text("-5.0")),
            (r#"VALUE("(-5)")"#, error("#VALUE!")),
            (r#"VALUE("1 1/0")"#, error("#VALUE!")),
            (r#"VALUE("$5%")"#, error("#VALUE!")),
            (r#"VALUE("1,23,4")"#, error("#VALUE!")),
        ],
    );
}

#[test]
fn ttest_distinguishes_a_single_blank_and_a_blank_area() {
    check(
        &mixed(),
        &[
            ("TTEST(A4,B1:B3,2,2)", error("#VALUE!")),
            ("TTEST(A4:A4,B1:B3,2,1)", error("#VALUE!")),
            ("TTEST(C1:C3,B1:B3,2,3)", error("#DIV/0!")),
        ],
    );
}

#[test]
fn xnpv_ignores_time_of_day() {
    let book = mixed();
    book.add_range(
        "Data",
        1,
        4,
        3,
        1,
        vec![Int(43831), Float(43862.75), Float(45293.5)],
    );
    check(
        &book,
        &[("XNPV(0.1,B1:B3,D1:D3)", Float(5.031846214704219))],
    );
}

#[test]
fn percentrank_uses_the_first_duplicate_but_interpolates_from_the_last() {
    let book = mixed();
    book.add_range("Data", 1, 3, 6, 1, [1, 2, 2, 2, 4, 5].map(Int).into());
    check(
        &book,
        &[
            ("PERCENTRANK(C1:C6,2)", Float(0.2)),
            ("PERCENTRANK(C1:C6,3)", Float(0.7)),
        ],
    );
}

#[test]
fn currency_and_percent_in_cells_and_criteria() {
    let book = mixed();
    book.set_cell("Data", 1, 3, text("€5"));
    book.set_cell("Data", 2, 3, Int(5));
    check(
        &book,
        &[
            (r#"VALUE("(5)%")"#, Float(-0.05)),
            (r#"COUNTIF(C1:C2,"€5")"#, Int(1)),
            ("COUNTIF(C1:C2,5)", Int(2)),
        ],
    );
}

#[test]
fn dated_text_with_an_explicit_year_and_time() {
    check(
        &mixed(),
        &[
            (r#"VALUE("Jan 2024")"#, Float(45292.0)),
            (r#"VALUE("5 January 2024")"#, Float(45296.0)),
            (r#"VALUE("1/2/24")"#, Float(45293.0)),
            (r#"VALUE("2024/1/2")"#, Float(45293.0)),
            (r#"VALUE("1-2-2024")"#, Float(45293.0)),
            (r#"VALUE("1/02/2024 12:30")"#, Float(45293.0 + 12.5 / 24.0)),
        ],
    );
}

#[test]
fn omitted_years_are_unsupported_only_when_the_answer_depends_on_the_clock() {
    let book = mixed();
    book.set_cell("Data", 1, 3, Int(46027));
    book.set_cell("Data", 2, 3, text("Jan 5"));
    for f in [
        r#"COUNTIF(C1:C1,"Jan 5")"#,
        r#"SUMIF(C1:C1,">January 5",B1)"#,
        "COUNTIF(C2:C2,46027)",
        "VALUE(C2)",
        r#"LCM("1/2",4)"#,
        r#""5 Jan"+1"#,
    ] {
        let expr = parse_expression("Data", f).unwrap();
        assert_eq!(
            evaluate_expression(book.ctx(), "Data", &expr),
            Err(crate::UNSUPPORTED_FORMULA),
            "{f}"
        );
    }
    check(
        &book,
        &[
            (r#"COUNTIF(B1:B10,"Jan 5")"#, Int(0)),
            (r#"COUNTIF(A1:A10,"<>Jan 5")"#, Int(10)),
        ],
    );
}

#[test]
fn mround_accepts_zero_and_small_multiples() {
    check(
        &mixed(),
        &[("MROUND(5,0)", Int(0)), ("MROUND(10,-3)", error("#NUM!"))],
    );
    let expr = parse_expression("Data", "MROUND(0.000000000000015,0.00000000000001)").unwrap();
    assert_eq!(
        evaluate_expression(mixed().ctx(), "Data", &expr).unwrap(),
        Float(2e-14)
    );
}

#[test]
fn scalar_series_values_coerce_text_and_preserve_errors() {
    check(
        &mixed(),
        &[
            (r#"FVSCHEDULE("5",B1:B3)"#, Float(120.)),
            ("FVSCHEDULE(A4,B1:B3)", Float(0.)),
            ("FVSCHEDULE(NA(),B1:B3)", error("#N/A")),
            (r#"SERIESSUM("5",1,1,B1:B3)"#, Float(430.)),
            ("SERIESSUM(2,A4,1,B1:B3)", Float(17.)),
            ("SERIESSUM(2,1,NA(),B1:B3)", error("#N/A")),
            ("SERIESSUM(TRUE,1,1,B1:B3)", error("#VALUE!")),
        ],
    );
}

#[test]
fn means_and_ztest_propagate_errors_and_coerce_direct_arguments() {
    let book = mixed();
    book.set_cell("Data", 1, 3, error("#N/A"));
    check(
        &book,
        &[
            ("HARMEAN(FALSE)", error("#NUM!")),
            (r#"HARMEAN("(5)")"#, error("#NUM!")),
            ("HARMEAN(TRUE,4)", Float(1.6)),
            ("GEOMEAN(TRUE,4)", Float(2.0)),
            ("HARMEAN(C1:C2,4)", error("#N/A")),
            ("GEOMEAN(C1:C2,4)", error("#N/A")),
            (r#"ZTEST(C1:C2,"x")"#, error("#VALUE!")),
            (r#"ZTEST(B1,"x")"#, error("#VALUE!")),
            (r#"ZTEST(B1:B3,"5")"#, Float(0.9999998982722693)),
            ("ZTEST(B1:B3,TRUE)", Float(0.041632258331775196)),
        ],
    );
}

#[test]
fn numeric_lookup_of_date_text_respects_both_epochs() {
    for (epoch, day) in [(false, 45293), (true, 43831)] {
        let book = TestEngine::new().with_date_system(epoch);
        book.add_range(
            "Data",
            1,
            1,
            7,
            1,
            vec![
                text("1/2/2024"),
                text("01/02/2024"),
                text("1/3/2024"),
                text("12/2/2024"),
                text("2024/1/2"),
                text("1/2/2023"),
                text("1/2/2024 12:00"),
            ],
        );
        book.set_cell("Data", 1, 2, Int(day));
        check(
            &book,
            &[
                ("COUNTIF(A1:A7,B1)", Int(3)),
                ("COUNTIF(A1:A7,B1+0.5)", Int(1)),
                ("COUNTIF(A1:A7,B1-0.00000000001)", Int(3)),
            ],
        );
    }
}

#[test]
fn text_converts_numeric_strings_before_the_text_placeholder() {
    check(
        &mixed(),
        &[
            (r#"TEXT("05","@")"#, text("5")),
            (r#"TEXT("50%","@")"#, text("0.5")),
            (r#"TEXT("$5","@")"#, text("5")),
            (r#"TEXT("1 1/2","@")"#, text("1.5")),
            (r#"TEXT("1/2/2024","@")"#, text("45293")),
            (r#"TEXT("12:30","@")"#, text("0.520833333")),
        ],
    );
}

#[test]
fn currency_input_uses_the_workbooks_current_region() {
    let mut uk = mixed();
    uk.country = Some(44);
    uk.set_cell("Data", 1, 3, text("£5"));
    uk.set_cell("Data", 2, 3, text("$5"));
    check(
        &uk,
        &[
            (r#"VALUE("$1,000")"#, error("#VALUE!")),
            (r#"VALUE("£1,000")"#, Float(1000.0)),
            (r#"COUNTIF(C1:C2,"£5")"#, Int(1)),
            ("C1+1", Float(6.0)),
            ("C2+1", error("#VALUE!")),
            (r#"TEXT("£5","0.00")"#, text("5.00")),
        ],
    );
    check(
        &mixed(),
        &[
            (r#"VALUE("$1,000")"#, Float(1000.0)),
            (r#"VALUE("£1,000")"#, error("#VALUE!")),
        ],
    );
}

#[test]
fn legacy_lookup_modes_and_referenced_text_indexes() {
    let book = mixed();
    book.add_range("Data", 1, 3, 3, 1, vec![Int(1), Int(1), Int(2)]);
    check(
        &book,
        &[
            ("MATCH(1,C1:C3,0.5)", Int(2)),
            ("MATCH(2,C1:C3,-0.5)", error("#N/A")),
            ("VLOOKUP(5,A1:B10,A2,0)", error("#REF!")),
            ("HLOOKUP(5,A1:B10,A2,0)", error("#REF!")),
            (r#"VLOOKUP(5,A1:B10,"x",0)"#, error("#VALUE!")),
        ],
    );
}

#[test]
fn ztest_reports_overflow_in_the_sample_deviation() {
    let book = mixed();
    book.add_range("Data", 1, 3, 2, 1, vec![Float(1e300), Float(-1e300)]);
    check(&book, &[("ZTEST(C1:C2,3)", error("#NUM!"))]);
}

#[test]
fn xnpv_rejects_text_payments_before_comparing_dates() {
    let book = mixed();
    check(
        &book,
        &[
            ("XNPV(0.1,A5:A7,B1:B3)", error("#VALUE!")),
            ("XNPV(0.1,A5:A7,A8:A10)", error("#VALUE!")),
        ],
    );
}
