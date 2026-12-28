use crate::engine::{EvalCtx, evaluate_expression, flatten_range_expr, to_number};
use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use std::ops::RangeInclusive;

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
    const FIRST: Self = Self {
        year: -262143,
        civil: civil::date(1857, 1, 1),
    };
    const LAST: Self = Self {
        year: 262142,
        civil: civil::date(1742, 12, 31),
    };

    pub(super) fn new(year: i32, month: i8, day: i8) -> Option<Self> {
        if !(Self::FIRST.year..=Self::LAST.year).contains(&year) {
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

pub(in crate::engine) fn calendar_parts(serial: f64, date1904: bool) -> Option<(i64, i64, i64)> {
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
    let before = text.len();
    let first = year(text)?;
    let year_first = before - text.len() > 2;
    let separator = text.chars().next()?;
    if !matches!(separator, '-' | '/') {
        return None;
    }
    *text = text.strip_prefix(separator)?;
    let second = digits(text, 2)? as i8;
    *text = text.strip_prefix(separator)?;
    if year_first {
        Date::new(first, second, digits(text, 2)? as i8)
    } else {
        let before = text.len();
        let mut year = year(text)?;
        if before - text.len() == 2 {
            year += if year < 30 { 2000 } else { 1900 };
        }
        Date::new(year, i8::try_from(first).ok()?, second)
    }
}

pub(super) fn month(name: &str) -> Option<i8> {
    static MONTHS: [&str; 12] = [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    ];
    MONTHS
        .iter()
        .position(|m| name.eq_ignore_ascii_case(m) || name.eq_ignore_ascii_case(&m[..3]))
        .map(|i| i as i8 + 1)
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
    let end = s.bytes().take_while(u8::is_ascii_alphabetic).count();
    let (name, tail) = s.split_at(end);
    let month = month(name)?;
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
        let (day, time) = if let Some(time) = parse_time_string(text) {
            (0.0, time)
        } else {
            let (date, time) = parse_datetime_string(text)?;
            (calendar_serial(date, date1904), time)
        };
        let serial = day + seconds_from_midnight(time) as f64 / SECONDS_PER_DAY;
        return valid_serial(serial, date1904).then_some(serial);
    }
    if !text.contains(['-', '/', ' ']) {
        return None;
    }
    let date = if text.as_bytes().first()?.is_ascii_alphabetic() {
        let (name, year) = text.split_once(' ')?;
        if year.len() != 4 || !year.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        Date::new(year.parse().ok()?, month(name)?, 1)?
    } else {
        parse_date_string(text)?
    };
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

/// The holidays of a WORKDAY or NETWORKDAYS list, in days after the
/// serial `start`.
///
/// Serials outside the calendar are kept: no walk can reach them.
pub(super) fn collect_holiday_offsets(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    expr: &Expr,
    start: i64,
) -> Result<Vec<i64>> {
    let range = flatten_range_expr(ctx, current_sheet, expr)?;
    Ok(range
        .values
        .iter()
        .filter_map(to_number)
        .map(|serial| (serial.floor() as i64).saturating_sub(start))
        .collect())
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
    /// The weekend as a bit set: bit 0 is Monday, bit 6 is Sunday.
    fn day_bits(&self) -> u8 {
        const SATURDAY_SUNDAY: u8 = 0b110_0000;
        match self {
            WeekendConfig::Code(2) => 0b100_0001,
            WeekendConfig::Code(3) => 0b000_0011,
            WeekendConfig::Code(4) => 0b000_0110,
            WeekendConfig::Code(5) => 0b000_1100,
            WeekendConfig::Code(6) => 0b001_1000,
            WeekendConfig::Code(7) => 0b011_0000,
            WeekendConfig::Code(11) => 0b100_0000,
            WeekendConfig::Code(code @ 12..=17) => 1 << (code - 12),
            WeekendConfig::Pattern(days) if days.len() == 7 => days
                .bytes()
                .rev()
                .fold(0, |bits, day| bits << 1 | u8::from(day == b'1')),
            WeekendConfig::Code(_) | WeekendConfig::Pattern(_) => SATURDAY_SUNDAY,
        }
    }
}

/// Which of the seven days from `start` on, walking by `step` (1 or -1)
/// days, fall on a weekend. The pattern repeats every week.
fn weekend_days(start: Date, step: i64, weekend: &WeekendConfig) -> [bool; 7] {
    let bits = weekend.day_bits();
    let first = i64::from(start.civil.weekday().to_monday_zero_offset());
    std::array::from_fn(|distance| {
        let weekday = (first + step * distance as i64).rem_euclid(7);
        bits >> weekday & 1 == 1
    })
}

/// Turn holiday offsets into distances walked by `step`, and keep those in
/// `reach` that take away a workday: sorted, without repeats or weekends.
fn holiday_distances(
    mut holidays: Vec<i64>,
    step: i64,
    weekend: &[bool; 7],
    reach: RangeInclusive<i64>,
) -> Vec<i64> {
    // Most of a long list is usually out of reach, so drop that before sorting.
    holidays.retain_mut(|day| {
        *day = day.saturating_mul(step);
        reach.contains(day) && !weekend[day.rem_euclid(7) as usize]
    });
    holidays.sort_unstable();
    holidays.dedup();
    holidays
}

/// The WORKDAY result, in days after `start`. `None` when it is outside the
/// calendar.
pub(super) fn workday_core(
    start: Date,
    days: i64,
    holidays: Vec<i64>,
    weekend: &WeekendConfig,
) -> Option<i64> {
    if days == 0 {
        return Some(0);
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
    // Each holiday moves the end by one workday at most. The start itself is
    // never counted.
    let reach = 1..=nth_workday(count + holidays.len() as i64);
    for holiday in holiday_distances(holidays, step, &weekend, reach) {
        if holiday > distance {
            break;
        }
        count += 1;
        distance = nth_workday(count);
    }
    let room = if step > 0 {
        Date::LAST.days_since(start)
    } else {
        start.days_since(Date::FIRST)
    };
    (distance <= room).then_some(distance * step)
}

pub(super) fn networkdays_core(
    start: Date,
    end: Date,
    holidays: Vec<i64>,
    weekend: &WeekendConfig,
) -> i64 {
    let span = end.days_since(start);
    let step = if span < 0 { -1 } else { 1 };
    let days = span.abs() + 1;

    // Each weekday occurs once per complete week, whatever the weekend is.
    let weekend = weekend_days(start, step, weekend);
    let mut count = 0;
    for (offset, is_weekend) in (0..).zip(weekend) {
        if !is_weekend {
            count += days / 7 + i64::from(offset < days % 7);
        }
    }
    count -= holiday_distances(holidays, step, &weekend, 0..=days - 1).len() as i64;

    count * step
}
