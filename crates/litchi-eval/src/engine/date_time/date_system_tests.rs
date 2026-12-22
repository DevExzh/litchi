use crate::engine::{evaluate_expression, test_helpers::TestEngine, to_number};
use crate::parser::parse_expression;
use litchi_core::sheet::CellValue;

fn value(engine: &TestEngine, formula: &str) -> f64 {
    let expr = parse_expression("Sheet1", formula).unwrap();
    let result = evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap();
    to_number(&result).unwrap_or_else(|| panic!("{formula}: {result:?}"))
}

#[test]
fn date_systems_shift_serials_without_shifting_calendar_results() {
    for date1904 in [false, true] {
        let offset = if date1904 { 0.0 } else { 1462.0 };
        let engine = TestEngine::new().with_date_system(date1904);
        engine.set_cell("Sheet1", 1, 1, CellValue::DateTime(43889.0 + offset));
        for (formula, serial) in [
            ("DATE(2024,2,29)", 43889.0),
            ("DATEVALUE(\"2024-02-29\")", 43889.0),
            ("EDATE(A1,1)", 43918.0),
            ("EOMONTH(A1,1)", 43920.0),
            ("WORKDAY(A1,1)", 43890.0),
            ("WORKDAY.INTL(A1,1,1)", 43890.0),
        ] {
            assert_eq!(
                value(&engine, formula),
                serial + offset,
                "{formula} date1904={date1904}"
            );
        }
        for (formula, expected) in [
            ("YEAR(A1)", 2024.0),
            ("MONTH(A1)", 2.0),
            ("DAY(A1)", 29.0),
            ("WEEKDAY(A1)", 5.0),
            ("WEEKNUM(A1,2)", 9.0),
            ("ISOWEEKNUM(A1)", 9.0),
            ("DAYS(DATE(2024,3,1),A1)", 1.0),
            ("DATEDIF(A1,DATE(2024,3,29),\"m\")", 1.0),
            ("DAYS360(DATE(2024,1,15),DATE(2024,4,15))", 90.0),
            ("YEARFRAC(DATE(2024,1,15),DATE(2024,4,15),0)", 0.25),
            ("HOUR(A1+0.5)", 12.0),
            ("TIME(6,30,0)", 6.5 / 24.0),
        ] {
            assert_eq!(
                value(&engine, formula),
                expected,
                "{formula} date1904={date1904}"
            );
        }
    }
}

#[test]
fn holiday_ranges_use_the_same_epoch_as_workday_endpoints() {
    for date1904 in [false, true] {
        let offset = if date1904 { 0.0 } else { 1462.0 };
        let engine = TestEngine::new().with_date_system(date1904);
        engine.set_cell("Sheet1", 1, 1, CellValue::DateTime(43889.0 + offset));
        engine.set_cell("Sheet1", 1, 2, CellValue::DateTime(43890.0 + offset));
        for formula in ["WORKDAY(A1,1,B1)", "WORKDAY.INTL(A1,1,1,B1)"] {
            assert_eq!(value(&engine, formula), 43893.0 + offset, "{formula}");
        }
        for formula in [
            "NETWORKDAYS(A1,DATE(2024,3,4),B1)",
            "NETWORKDAYS.INTL(A1,DATE(2024,3,4),1,B1)",
        ] {
            assert_eq!(value(&engine, formula), 2.0, "{formula}");
        }
    }
}

#[test]
fn calendar_components_include_the_extra_day_only_in_the_1900_system() {
    let engine = TestEngine::new();
    for (formula, expected) in [
        ("DATE(0,1,1)", 1.0),
        ("DATE(1900,1,32)", 32.0),
        ("DATE(1900,2,29)", 60.0),
        ("DATE(1900,3,0)", 60.0),
        ("DATE(1900,1,22222)", 22222.0),
        ("DATE(1900,13,1)", 367.0),
        ("DATE(1901,0,31)", 366.0),
        ("DATEVALUE(\"1900-02-28\")", 59.0),
        ("DATE(9999,12,31)", 2_958_465.0),
        ("DAY(0.75)", 0.0),
        ("YEAR(1)", 1900.0),
        ("MONTH(60)", 2.0),
        ("DAY(60.75)", 29.0),
        ("DAY(61)", 1.0),
        ("WEEKDAY(1)", 1.0),
        ("DAYS(61,59)", 2.0),
    ] {
        assert_eq!(value(&engine, formula), expected, "{formula}");
    }
    let mac = TestEngine::new().with_date_system(true);
    for (formula, expected) in [
        ("DATE(1904,1,1)", 0.0),
        ("DATE(1904,2,29)", 59.0),
        ("DATE(9999,12,31)", 2_957_003.0),
        ("YEAR(0)", 1904.0),
        ("DAY(0)", 1.0),
        ("DAY(60)", 1.0),
        ("MONTH(60)", 3.0),
    ] {
        assert_eq!(value(&mac, formula), expected, "{formula}");
    }
}

#[test]
fn invalid_calendar_arguments_do_not_overflow_date_arithmetic() {
    let engine = TestEngine::new();
    for formula in [
        "DATE(2000,1,100000000000000000)",
        "DATE(2000,-2147483648,1)",
        "DATE(9999,12,32)",
        "DAY(100000000000000000)",
        "MONTH(-10)",
        "YEAR(-10)",
    ] {
        let expr = parse_expression("Sheet1", formula).unwrap();
        let computed = evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap();
        assert_eq!(computed, CellValue::Error("#NUM!".into()), "{formula}");
    }
    for formula in [
        "IFERROR(EDATE(300,2147483647),0)",
        "IFERROR(WORKDAY(300,-10000000000000000000),0)",
    ] {
        assert_eq!(value(&engine, formula), 0.0, "{formula}");
    }
}

#[test]
fn formatted_clock_and_date_text_can_feed_other_formulas() {
    for system in [false, true] {
        let engine = TestEngine::new().with_date_system(system);
        let date = if system { 42021.0 } else { 43483.0 };
        for (formula, expected) in [
            (r#""15:43:09"+0"#, 56589.0 / 86400.0),
            (r#""3:43 PM"+0"#, 56580.0 / 86400.0),
            (r#"TEXT("15:43:09","H:MM:ss AM/PM")+0"#, 56589.0 / 86400.0),
            (r#""01/18/2019"+0"#, date),
            (r#""18-Jan-2019"+0"#, date),
            (r#""18 Jan 2019"+0"#, date),
            (r#"IFERROR("15.43.09"+0, -1)"#, -1.0),
            (r#"IFERROR("18/01/2019"+0, -1)"#, -1.0),
        ] {
            assert_eq!(
                value(&engine, formula),
                expected,
                "{formula} date1904={system}"
            );
        }
    }
}

#[test]
fn month_ends_and_weekday_conventions() {
    let engine = TestEngine::new();
    for (formula, expected) in [
        ("EDATE(DATE(2024,1,31),1)", 45351.0),
        ("EOMONTH(DATE(2024,3,31),-1)", 45351.0),
        ("DATEDIF(DATE(2024,1,31),DATE(2024,2,29),\"m\")", 1.0),
        ("YEARFRAC(DATE(2024,1,31),DATE(2024,2,29),2)", 29.0 / 360.0),
        ("WEEKDAY(45351,3)", 3.0),
        ("WORKDAY(45352,1)", 45355.0),
        ("NETWORKDAYS(45355,45352)", -2.0),
        ("EOMONTH(2958465,0)", 2958465.0),
    ] {
        assert_eq!(value(&engine, formula), expected, "{formula}");
    }
}

#[test]
fn date_text_and_serial_arithmetic_keep_their_original_ranges() {
    let engine = TestEngine::new();
    for (formula, expected) in [
        ("DATEVALUE(\"29-fEb-2024\")", 45351.0),
        ("DATEVALUE(\"29 FEB 2024\")", 45351.0),
        ("DATEVALUE(\"2/29/2024\")", 45351.0),
        ("TIMEVALUE(\"3:4pm\")", 54240.0 / 86400.0),
        ("TIMEVALUE(\"23:59:60\")", 86399.0 / 86400.0),
        ("DATEVALUE(\"+10000-01-01\")", 2958466.0),
        ("EDATE(2958465,1)", 2958496.0),
        ("DATE(9999,13,0)", 2958465.0),
    ] {
        assert_eq!(value(&engine, formula), expected, "{formula}");
    }
}
