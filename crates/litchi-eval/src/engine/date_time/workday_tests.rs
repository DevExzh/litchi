use super::helpers::{Date, WeekendConfig, networkdays_core, serial_to_excel_date, workday_core};
use crate::engine::{evaluate_expression, test_helpers::TestEngine};
use crate::parser::parse_expression;
use litchi_core::sheet::CellValue;

/// 31 December 262142 and 1 January -262143 in the 1900 system.
const LAST: i64 = 95_051_805;
const FIRST: i64 = -96_439_723;

fn day(serial: i64) -> Date {
    serial_to_excel_date(serial as f64, false).unwrap()
}

/// Weekday names from the WORKDAY.INTL weekend table, Monday first.
fn is_weekend(serial: i64, weekend: &WeekendConfig) -> bool {
    let weekday = day(serial).civil.weekday().to_monday_zero_offset() as usize;
    let name = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"][weekday];
    let names = match weekend {
        WeekendConfig::Pattern(days) if days.len() == 7 => {
            return days.as_bytes()[weekday] == b'1';
        },
        WeekendConfig::Code(2) => "Sun Mon",
        WeekendConfig::Code(3) => "Mon Tue",
        WeekendConfig::Code(4) => "Tue Wed",
        WeekendConfig::Code(5) => "Wed Thu",
        WeekendConfig::Code(6) => "Thu Fri",
        WeekendConfig::Code(7) => "Fri Sat",
        WeekendConfig::Code(11) => "Sun",
        WeekendConfig::Code(12) => "Mon",
        WeekendConfig::Code(13) => "Tue",
        WeekendConfig::Code(14) => "Wed",
        WeekendConfig::Code(15) => "Thu",
        WeekendConfig::Code(16) => "Fri",
        WeekendConfig::Code(17) => "Sat",
        _ => "Sat Sun",
    };
    names.contains(name)
}

fn is_workday(serial: i64, holidays: &[i64], weekend: &WeekendConfig) -> bool {
    !is_weekend(serial, weekend) && !holidays.contains(&serial)
}

/// WORKDAY one day at a time.
fn walk(start: i64, days: i64, holidays: &[i64], weekend: &WeekendConfig) -> Option<i64> {
    let mut at = start;
    let mut left = days.abs();
    while left > 0 {
        at += days.signum();
        if !(FIRST..=LAST).contains(&at) {
            return None;
        }
        left -= i64::from(is_workday(at, holidays, weekend));
    }
    Some(at)
}

fn check(start: i64, holidays: &[i64], weekend: &WeekendConfig) {
    let offsets: Vec<i64> = holidays.iter().map(|day| day - start).collect();
    for days in -24..=24 {
        assert_eq!(
            workday_core(day(start), days, offsets.clone(), weekend).map(|offset| start + offset),
            walk(start, days, holidays, weekend),
            "WORKDAY {start} {days} {holidays:?} {weekend:?}"
        );
        let end = start + days;
        if !(FIRST..=LAST).contains(&end) {
            continue;
        }
        let count = (start.min(end)..=start.max(end))
            .filter(|&at| is_workday(at, holidays, weekend))
            .count() as i64;
        assert_eq!(
            networkdays_core(day(start), day(end), offsets.clone(), weekend),
            if days < 0 { -count } else { count },
            "NETWORKDAYS {start} {end} {holidays:?} {weekend:?}"
        );
    }
}

fn weekends() -> impl Iterator<Item = WeekendConfig> {
    (0..=18).map(WeekendConfig::Code).chain(
        [
            "0000000", "1000000", "1011000", "0101010", "1111110", "0111111", "111", "",
        ]
        .map(|mask| WeekendConfig::Pattern(mask.into())),
    )
}

#[test]
fn results_match_a_daily_walk() {
    // 45348 is Monday 26 February 2024, so every weekday starts a walk.
    for start in 45348..45355 {
        for weekend in weekends() {
            for holidays in [
                &[][..],
                &[start],
                &[start + 1, start - 1],
                // Unsorted, repeated, next to each other and on weekends.
                &[
                    start + 9,
                    start + 2,
                    start + 3,
                    start + 9,
                    start - 4,
                    start + 5,
                    start + 6,
                    start - 11,
                    start - 4,
                    start - 5,
                    start + 400,
                ],
            ] {
                check(start, holidays, &weekend);
            }
        }
    }
}

#[test]
fn walks_cross_the_start_of_the_1900_calendar() {
    for start in [-1, 0, 1, 58, 59, 60, 61, 62] {
        for weekend in [WeekendConfig::Code(1), WeekendConfig::Code(12)] {
            check(start, &[61, 59, 60, 1], &weekend);
        }
    }
}

#[test]
fn walks_stop_at_both_ends_of_the_calendar() {
    for weekend in weekends() {
        for near in 0..9 {
            check(
                LAST - near,
                &[LAST + 1, LAST, LAST - 3, i64::MAX / 2],
                &weekend,
            );
            check(
                FIRST + near,
                &[FIRST - 1, FIRST + 2, FIRST, i64::MIN / 2],
                &weekend,
            );
        }
    }
    let every_day = WeekendConfig::Pattern("0000000".into());
    let far = 2_958_465;
    for (start, days, expected) in [
        (0, far, Some(far)),
        (0, far + 1, None),
        (0, -far - 1, None),
        (0, i64::MIN, None),
        (LAST - far, far, Some(LAST)),
        (LAST - far + 1, far, None),
        (FIRST + far, -far, Some(FIRST)),
        (FIRST + far - 1, -far, None),
    ] {
        assert_eq!(
            workday_core(day(start), days, vec![], &every_day).map(|offset| start + offset),
            expected,
            "{start} {days}"
        );
    }
}

#[test]
fn a_week_without_workdays_has_no_result() {
    let weekend = WeekendConfig::Pattern("1111111".into());
    let start = day(45351);
    for holidays in [vec![], vec![1]] {
        for (days, expected) in [(0, Some(0)), (1, None), (-1, None)] {
            assert_eq!(
                workday_core(start, days, holidays.clone(), &weekend),
                expected
            );
        }
        assert_eq!(networkdays_core(start, day(46000), holidays, &weekend), 0);
    }
}

#[test]
fn each_holiday_stepped_over_can_bring_the_next_one_into_reach() {
    let start = 45348;
    for weekend in weekends() {
        for length in [1, 2, 7, 40] {
            // A run of holidays right after the start, on both sides, in
            // reverse order and repeated.
            let run: Vec<i64> = (1..=length)
                .rev()
                .flat_map(|distance| [start + distance, start - distance, start + distance])
                .collect();
            check(start, &run, &weekend);

            // Every holiday lies on the day the count would end without it.
            for step in [1, -1] {
                let mut chain = vec![];
                for _ in 0..length {
                    chain.extend(walk(start, 3 * step, &chain, &weekend));
                }
                check(start, &chain, &weekend);
            }
        }
    }
}

#[test]
fn holiday_cells_outside_the_calendar_are_never_reached() {
    for date1904 in [false, true] {
        let engine = TestEngine::new().with_date_system(date1904);
        let list = [
            f64::INFINITY,
            f64::NEG_INFINITY,
            1e300,
            -1e300,
            1e18,
            96_000_000.0,
            -97_000_000.0,
            45352.75,
        ];
        for (row, holiday) in list.into_iter().enumerate() {
            engine.set_cell("Sheet1", row as u32 + 1, 8, CellValue::Float(holiday));
        }
        for (formula, expected) in [
            ("WORKDAY.INTL(45351,1,\"0000000\",H1:H8)", 45353.0),
            ("WORKDAY.INTL(45353.5,-1,\"0000000\",H1:H8)", 45351.0),
            ("NETWORKDAYS.INTL(45351,45353,\"0000000\",H1:H8)", 2.0),
            ("NETWORKDAYS.INTL(45353,45351,\"0000000\",H1:H8)", -2.0),
        ] {
            let expr = parse_expression("Sheet1", formula).unwrap();
            let result = evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap();
            let number = crate::engine::to_number(&result);
            assert_eq!(number, Some(expected), "{formula} date1904={date1904}");
        }
    }
}

#[test]
fn formulas_agree_with_known_dates_in_both_date_systems() {
    for (date1904, cases) in [
        (
            false,
            [
                ("WORKDAY(59,1)", 60.0),
                ("WORKDAY(60,1)", 61.0),
                ("WORKDAY(61,-1)", 60.0),
                ("WORKDAY(58,3,H1:H3)", 65.0),
                ("NETWORKDAYS(58,65,H1:H3)", 4.0),
                ("NETWORKDAYS(65,58,H1:H3)", -4.0),
                ("WORKDAY.INTL(59,2,\"0000000\",H1:H3)", 63.0),
            ],
        ),
        (
            true,
            [
                // 29 February 1904 is serial 59, a Monday.
                ("WORKDAY(59,1)", 60.0),
                ("WORKDAY(60,1)", 61.0),
                ("WORKDAY(61,-1)", 60.0),
                ("WORKDAY(58,3,H1:H3)", 63.0),
                ("NETWORKDAYS(58,65,H1:H3)", 3.0),
                ("NETWORKDAYS(65,58,H1:H3)", -3.0),
                ("WORKDAY.INTL(59,2,\"0000000\",H1:H3)", 63.0),
            ],
        ),
    ] {
        let engine = TestEngine::new().with_date_system(date1904);
        for (row, holiday) in [61.0, 60.0, 61.0].into_iter().enumerate() {
            engine.set_cell("Sheet1", row as u32 + 1, 8, CellValue::Float(holiday));
        }
        for (formula, expected) in cases {
            let expr = parse_expression("Sheet1", formula).unwrap();
            let result = evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap();
            let number = crate::engine::to_number(&result);
            assert_eq!(number, Some(expected), "{formula} date1904={date1904}");
        }
    }
}
