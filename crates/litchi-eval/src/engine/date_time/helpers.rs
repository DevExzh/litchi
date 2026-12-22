use crate::engine::{EvalCtx, evaluate_expression, flatten_range_expr, to_number};
use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use jiff::{
    SignedDuration,
    civil::{self, DateTime, Time, Weekday},
};

pub(crate) const SECONDS_PER_DAY: f64 = 86_400.0;

pub(super) fn number_arg(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    expr: &Expr,
) -> Result<Option<f64>> {
    let v = evaluate_expression(ctx, current_sheet, expr)?;
    Ok(to_number(&v))
}

// Some formulas accept serials beyond the workbook display limits, and
// DATE can normalize a month outside those limits back into range. Keep
// the actual year alongside a civil day in the same Gregorian cycle.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct Date {
    pub(super) year: i32,
    pub(super) civil: civil::Date,
}

const CYCLE_DAYS: i64 = 146097;

impl Date {
    pub(super) fn new(year: i32, month: i8, day: i8) -> Option<Self> {
        if !(-262143..=262142).contains(&year) {
            return None;
        }
        let civil = civil::Date::new(1600 + year.rem_euclid(400) as i16, month, day).ok()?;
        Some(Self { year, civil })
    }
    pub(super) fn last_of_month(self) -> Self {
        Self {
            civil: self.civil.last_of_month(),
            ..self
        }
    }
    fn plus_days(self, days: i64) -> Option<Self> {
        let shifted = self
            .civil
            .checked_add(SignedDuration::from_secs(
                days.rem_euclid(CYCLE_DAYS) * 86400,
            ))
            .ok()?;
        let cycles = i32::try_from(days.div_euclid(CYCLE_DAYS)).ok()?;
        let years = i32::from(shifted.year() - self.civil.year());
        let year = cycles
            .checked_mul(400)?
            .checked_add(self.year)?
            .checked_add(years)?;
        Self::new(year, shifted.month(), shifted.day())
    }
    pub(super) fn days_since(self, other: Self) -> i64 {
        let cycles = self.year.div_euclid(400) - other.year.div_euclid(400);
        i64::from(cycles) * CYCLE_DAYS + self.civil.duration_since(other.civil).as_secs() / 86400
    }
}

fn date_epoch(date1904: bool) -> Date {
    if date1904 {
        Date {
            year: 1904,
            civil: civil::date(1904, 1, 1),
        }
    } else {
        Date {
            year: 1899,
            civil: civil::date(1899, 12, 30),
        }
    }
}

pub(super) fn date_to_excel_serial(date: Date, date1904: bool) -> f64 {
    date.days_since(date_epoch(date1904)) as f64
}

pub(super) fn datetime_to_excel_serial(dt: DateTime, date1904: bool) -> f64 {
    let date_serial = date_to_excel_serial(
        Date::new(dt.year().into(), dt.month(), dt.day()).expect("valid civil date"),
        date1904,
    );
    let seconds = seconds_from_midnight(dt.time()) as f64;
    date_serial + seconds / SECONDS_PER_DAY
}

pub(super) fn serial_to_excel_date(serial: f64, date1904: bool) -> Option<Date> {
    date_epoch(date1904).plus_days(serial.floor() as i64)
}

/// The 1900 workbook calendar inserts a fictitious leap day. Serial
/// arithmetic and weekdays count that day. Calendar labels before it
/// are one day ahead of the continuous timeline used for differences.
pub(super) fn calendar_serial(date: Date, date1904: bool) -> f64 {
    let serial = date_to_excel_serial(date, date1904);
    if !date1904 && serial <= 60.0 {
        serial - 1.0
    } else {
        serial
    }
}

fn valid_serial(serial: f64, date1904: bool) -> bool {
    // The last representable date is 31 December 9999.
    let end = if date1904 { 2_957_004.0 } else { 2_958_466.0 };
    (0.0..end).contains(&serial)
}

pub(super) fn calendar_parts(serial: f64, date1904: bool) -> Option<(i64, i64, i64)> {
    if !valid_serial(serial, date1904) {
        return None;
    }
    let mut day = serial.floor();
    if !date1904 {
        if day == 0.0 {
            return Some((1900, 1, 0));
        }
        if day == 60.0 {
            return Some((1900, 2, 29));
        }
        if day < 60.0 {
            day += 1.0;
        }
    }
    let date = serial_to_excel_date(day, date1904)?;
    Some((
        date.year.into(),
        date.civil.month().into(),
        date.civil.day().into(),
    ))
}

pub(super) fn make_date_serial(year: f64, month: f64, day: f64, date1904: bool) -> Option<f64> {
    let mut year = year.trunc() as i32;
    if !(0..=9999).contains(&year) {
        return None;
    }
    if year < 1900 {
        year += 1900;
    }

    // Normalize months first. Add the day in serial space so the extra
    // day in February 1900 participates in both overflow and underflow.
    let month = (month.trunc() as i32).checked_sub(1)?;
    year = year.checked_add(month.div_euclid(12))?;
    let month = (month.rem_euclid(12) + 1) as i8;
    let first = Date::new(year, month, 1)?;
    let serial = calendar_serial(first, date1904) + day.trunc() - 1.0;
    valid_serial(serial, date1904).then_some(serial)
}

pub(super) fn seconds_from_midnight(time: Time) -> i64 {
    time.duration_since(Time::MIN).as_secs()
}

// Numeric fields in workbook text accept one or two digits. A year
// wider than four digits needs an explicit sign.
fn digits(text: &mut &str, width: usize) -> Option<i32> {
    let s = text.trim_start();
    let n = s.bytes().take(width).take_while(u8::is_ascii_digit).count();
    let (value, tail) = s.split_at(n);
    *text = tail;
    value.parse().ok()
}

fn year(text: &mut &str) -> Option<i32> {
    *text = text.trim_start();
    if let Some(rest) = text.strip_prefix(['+', '-']) {
        let negative = text.starts_with('-');
        *text = rest;
        if !rest.as_bytes().first()?.is_ascii_digit() {
            return None;
        }
        let y = digits(text, usize::MAX)?;
        Some(if negative { -y } else { y })
    } else {
        digits(text, 4)
    }
}

fn numeric_date(text: &mut &str) -> Option<Date> {
    if text.contains('/') {
        let month = digits(text, 2)? as i8;
        *text = text.strip_prefix('/')?;
        let day = digits(text, 2)? as i8;
        *text = text.strip_prefix('/')?;
        Date::new(year(text)?, month, day)
    } else {
        let y = year(text)?;
        *text = text.strip_prefix('-')?;
        let month = digits(text, 2)? as i8;
        *text = text.strip_prefix('-')?;
        Date::new(y, month, digits(text, 2)? as i8)
    }
}

pub(super) fn parse_date_string(mut s: &str) -> Option<Date> {
    let mut rest = s;
    if let Some(date) = numeric_date(&mut rest)
        && rest.is_empty()
    {
        return Some(date);
    }
    let day = digits(&mut s, 2)? as i8;
    let dashed = s.starts_with('-');
    s = if dashed { &s[1..] } else { s.trim_start() };
    let (abbr, tail) = s.split_at_checked(3)?;
    let month = [
        "jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec",
    ]
    .iter()
    .position(|m| abbr.eq_ignore_ascii_case(m))? as i8
        + 1;
    let mut rest = if dashed {
        tail.strip_prefix('-')?
    } else {
        tail
    };
    let date = Date::new(year(&mut rest)?, month, day)?;
    rest.is_empty().then_some(date)
}

fn clock(mut text: &str, allow_meridiem: bool) -> Option<Time> {
    let mut hour = digits(&mut text, 2)? as i8;
    text = text.strip_prefix(':')?;
    let minute = digits(&mut text, 2)? as i8;
    let second = if let Some(rest) = text.strip_prefix(':') {
        text = rest;
        digits(&mut text, 2)? as i8
    } else {
        0
    };
    if !text.is_empty() {
        if !allow_meridiem || !(1..=12).contains(&hour) {
            return None;
        }
        let marker = text.trim_start();
        hour %= 12;
        if marker.eq_ignore_ascii_case("pm") {
            hour += 12;
        } else if !marker.eq_ignore_ascii_case("am") {
            return None;
        }
    }
    // TIMEVALUE counts whole seconds from midnight. A leap second
    // has the same whole-second index as the preceding second.
    Time::new(hour, minute, if second == 60 { 59 } else { second }, 0).ok()
}

pub(super) fn parse_time_string(s: &str) -> Option<Time> {
    clock(s, true)
}

/// A time or a date produced by TEXT can feed another calculation.
/// Keep time values fractional and respect the workbook epoch for dates.
pub(crate) fn serial_from_text(text: &str, date1904: bool) -> Option<f64> {
    let text = text.trim();
    if text.contains(':') {
        let time = parse_time_string(text)?;
        return Some(seconds_from_midnight(time) as f64 / SECONDS_PER_DAY);
    }
    if !text.contains(['-', '/', ' ']) {
        return None;
    }
    let date = parse_date_string(text)?;
    let serial = calendar_serial(date, date1904);
    valid_serial(serial, date1904).then_some(serial)
}

fn parse_datetime_string(mut s: &str) -> Option<(Date, Time)> {
    let date = numeric_date(&mut s)?;
    Some((date, clock(s, false)?))
}

pub(super) fn coerce_date_value(value: &CellValue, date1904: bool) -> Option<Date> {
    if let Some(n) = to_number(value)
        && let Some(date) = serial_to_excel_date(n, date1904)
    {
        return Some(date);
    }
    if let CellValue::String(s) = value {
        let trimmed = s.trim();
        if let Some((date, _)) = parse_datetime_string(trimmed) {
            return Some(date);
        }
        if let Some(d) = parse_date_string(trimmed) {
            return Some(d);
        }
    }
    None
}

pub(super) fn coerce_time_fraction(value: &CellValue) -> Option<f64> {
    if let Some(n) = to_number(value) {
        let frac = n.fract();
        return Some(if frac < 0.0 { (frac + 1.0) % 1.0 } else { frac });
    }
    if let CellValue::String(s) = value {
        let trimmed = s.trim();
        if let Some((_, time)) = parse_datetime_string(trimmed) {
            return Some(seconds_from_midnight(time) as f64 / SECONDS_PER_DAY);
        }
        if let Some(t) = parse_time_string(trimmed) {
            return Some(seconds_from_midnight(t) as f64 / SECONDS_PER_DAY);
        }
    }
    None
}

pub(super) fn weekday_number(weekday: Weekday, return_type: i32) -> Option<i64> {
    let num = match return_type {
        1 => weekday.to_sunday_zero_offset() as i64 + 1,
        2 => weekday.to_monday_zero_offset() as i64 + 1,
        3 => weekday.to_monday_zero_offset() as i64,
        _ => return None,
    };
    Some(num)
}

pub(super) fn weeknum_value(date: Date, return_type: i32) -> Option<i64> {
    let start_weekday = match return_type {
        1 => Weekday::Sunday,
        2 => Weekday::Monday,
        _ => return None,
    };
    let first = date.civil.first_of_year().weekday().to_monday_zero_offset();
    let offset = (first - start_weekday.to_monday_zero_offset()).rem_euclid(7);
    Some((i64::from(date.civil.day_of_year()) - 1 + i64::from(offset)) / 7 + 1)
}

pub(super) fn add_months(date: Date, months: i32) -> Option<Date> {
    let index = i32::from(date.civil.month() - 1).checked_add(months)?;
    let year = date.year + index.div_euclid(12);
    let month = (index.rem_euclid(12) + 1) as i8;
    let first = Date::new(year, month, 1)?;
    Date::new(
        year,
        month,
        date.civil.day().min(first.civil.days_in_month()),
    )
}

pub(super) fn collect_holiday_dates(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    expr: &Expr,
) -> Result<Vec<Date>> {
    let range = flatten_range_expr(ctx, current_sheet, expr)?;
    let mut out = Vec::new();
    for v in &range.values {
        if let Some(n) = to_number(v)
            && let Some(d) = serial_to_excel_date(n, ctx.is_1904_date_system())
        {
            out.push(d);
        }
    }
    Ok(out)
}

#[derive(Debug, Clone)]
pub(super) enum WeekendConfig {
    Code(i32),
    Pattern(String),
}

impl Default for WeekendConfig {
    fn default() -> Self {
        WeekendConfig::Code(1)
    }
}

impl WeekendConfig {
    pub(super) fn is_weekend(&self, weekday: Weekday) -> bool {
        match self {
            WeekendConfig::Code(c) => match c {
                1 => matches!(weekday, Weekday::Saturday | Weekday::Sunday),
                2 => matches!(weekday, Weekday::Sunday | Weekday::Monday),
                3 => matches!(weekday, Weekday::Monday | Weekday::Tuesday),
                4 => matches!(weekday, Weekday::Tuesday | Weekday::Wednesday),
                5 => matches!(weekday, Weekday::Wednesday | Weekday::Thursday),
                6 => matches!(weekday, Weekday::Thursday | Weekday::Friday),
                7 => matches!(weekday, Weekday::Friday | Weekday::Saturday),
                11 => matches!(weekday, Weekday::Sunday),
                12 => matches!(weekday, Weekday::Monday),
                13 => matches!(weekday, Weekday::Tuesday),
                14 => matches!(weekday, Weekday::Wednesday),
                15 => matches!(weekday, Weekday::Thursday),
                16 => matches!(weekday, Weekday::Friday),
                17 => matches!(weekday, Weekday::Saturday),
                _ => matches!(weekday, Weekday::Saturday | Weekday::Sunday), // Default
            },
            WeekendConfig::Pattern(p) => {
                if p.len() != 7 {
                    return matches!(weekday, Weekday::Saturday | Weekday::Sunday);
                }
                let idx = weekday.to_monday_zero_offset() as usize;
                p.as_bytes().get(idx) == Some(&b'1')
            },
        }
    }
}

/// Which of the seven days from `start` on, walking by `step` (1 or -1)
/// days, fall on a weekend. The pattern repeats every week.
fn weekend_days(start: Date, step: i64, weekend: &WeekendConfig) -> [bool; 7] {
    let mut weekday = start.civil.weekday();
    std::array::from_fn(|_| {
        let is_weekend = weekend.is_weekend(weekday);
        weekday = weekday.wrapping_add(step);
        is_weekend
    })
}

/// Distances from `start`, walking by `step`, of the holidays that take
/// away a workday: sorted, without repeats, weekends or days behind `start`.
fn holiday_distances(start: Date, step: i64, holidays: &[Date], weekend: &[bool; 7]) -> Vec<i64> {
    let mut distances: Vec<i64> = holidays
        .iter()
        .map(|day| day.days_since(start) * step)
        .filter(|&distance| distance >= 0 && !weekend[(distance % 7) as usize])
        .collect();
    distances.sort_unstable();
    distances.dedup();
    distances
}

pub(super) fn workday_core(
    start: Date,
    days: i64,
    holidays: &[Date],
    weekend: &WeekendConfig,
) -> Option<Date> {
    if days == 0 {
        return Some(start);
    }

    // Even with no weekends an offset larger than the full workbook
    // calendar can never yield a date.
    if days.unsigned_abs() > 2_958_465 {
        return None;
    }
    let step = days.signum();
    let weekend = weekend_days(start, step, weekend);

    // Distances of the workdays in the first week after `start`.
    let mut week = [0i64; 7];
    let mut per_week = 0;
    for distance in 1..=7 {
        if !weekend[distance % 7] {
            week[per_week] = distance as i64;
            per_week += 1;
        }
    }
    if per_week == 0 {
        return None;
    }

    // Place the workday by whole weeks, then move it one workday further
    // for every holiday it reaches.
    let nth_workday = |n: i64| {
        let n = n - 1;
        n / per_week as i64 * 7 + week[(n % per_week as i64) as usize]
    };
    let mut count = days.abs();
    let mut distance = nth_workday(count);
    for holiday in holiday_distances(start, step, holidays, &weekend) {
        if holiday > distance {
            break;
        }
        // The start itself is never counted.
        if holiday > 0 {
            count += 1;
            distance = nth_workday(count);
        }
    }
    start.plus_days(distance * step)
}

pub(super) fn networkdays_core(
    start: Date,
    end: Date,
    holidays: &[Date],
    weekend: &WeekendConfig,
) -> i64 {
    let (from, to, sign) = if start <= end {
        (start, end, 1)
    } else {
        (end, start, -1)
    };

    // Each weekday occurs once per complete week, whatever the weekend is.
    let days = to.days_since(from) + 1;
    let weekend = weekend_days(from, 1, weekend);
    let mut count = 0;
    for (offset, is_weekend) in (0..).zip(weekend) {
        if !is_weekend {
            count += days / 7 + i64::from(offset < days % 7);
        }
    }
    for holiday in holiday_distances(from, 1, holidays, &weekend) {
        if holiday >= days {
            break;
        }
        count -= 1;
    }

    count * sign
}
