use crate::engine::{EvalCtx, evaluate_expression, flatten_range_expr, to_number};
use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use chrono::{Datelike, Duration, NaiveDate, NaiveDateTime, NaiveTime, Timelike, Weekday};

pub(crate) const SECONDS_PER_DAY: f64 = 86_400.0;

pub(super) fn number_arg(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    expr: &Expr,
) -> Result<Option<f64>> {
    let v = evaluate_expression(ctx, current_sheet, expr)?;
    Ok(to_number(&v))
}

fn date_epoch(date1904: bool) -> NaiveDate {
    if date1904 {
        NaiveDate::from_ymd_opt(1904, 1, 1).expect("valid 1904 epoch")
    } else {
        NaiveDate::from_ymd_opt(1899, 12, 30).expect("valid 1900 compatibility epoch")
    }
}

pub(super) fn date_to_excel_serial(date: NaiveDate, date1904: bool) -> f64 {
    let base = date_epoch(date1904);
    let days = (date - base).num_days();
    days as f64
}

pub(super) fn datetime_to_excel_serial(dt: NaiveDateTime, date1904: bool) -> f64 {
    let date_serial = date_to_excel_serial(dt.date(), date1904);
    let seconds = dt.time().num_seconds_from_midnight() as f64;
    date_serial + seconds / SECONDS_PER_DAY
}

pub(super) fn serial_to_excel_date(serial: f64, date1904: bool) -> Option<NaiveDate> {
    let base = date_epoch(date1904);
    let days = serial.floor() as i64;
    base.checked_add_signed(Duration::try_days(days)?)
}

/// The 1900 workbook calendar inserts a fictitious leap day. Serial
/// arithmetic and weekdays count that day. Calendar labels before it
/// are one day ahead of the continuous timeline used for differences.
pub(super) fn calendar_serial(date: NaiveDate, date1904: bool) -> f64 {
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
    Some((date.year().into(), date.month().into(), date.day().into()))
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
    let month = (month.rem_euclid(12) + 1) as u32;
    let first = NaiveDate::from_ymd_opt(year, month, 1)?;
    let serial = calendar_serial(first, date1904) + day.trunc() - 1.0;
    valid_serial(serial, date1904).then_some(serial)
}

pub(super) fn parse_date_string(s: &str) -> Option<NaiveDate> {
    ["%Y-%m-%d", "%m/%d/%Y", "%d-%b-%Y", "%d %b %Y"]
        .iter()
        .find_map(|fmt| NaiveDate::parse_from_str(s, fmt).ok())
}

pub(super) fn parse_time_string(s: &str) -> Option<NaiveTime> {
    ["%H:%M:%S", "%H:%M", "%I:%M:%S %p", "%I:%M %p"]
        .iter()
        .find_map(|fmt| NaiveTime::parse_from_str(s, fmt).ok())
}

/// A time or a date produced by TEXT can feed another calculation.
/// Keep time values fractional and respect the workbook epoch for dates.
pub(crate) fn serial_from_text(text: &str, date1904: bool) -> Option<f64> {
    let text = text.trim();
    if text.contains(':') {
        let time = parse_time_string(text)?;
        return Some(f64::from(time.num_seconds_from_midnight()) / SECONDS_PER_DAY);
    }
    if !text.contains(['-', '/', ' ']) {
        return None;
    }
    let date = parse_date_string(text)?;
    let serial = calendar_serial(date, date1904);
    valid_serial(serial, date1904).then_some(serial)
}

pub(super) fn parse_datetime_string(s: &str) -> Option<NaiveDateTime> {
    const FORMATS: &[&str] = &[
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%m/%d/%Y %H:%M:%S",
        "%m/%d/%Y %H:%M",
    ];
    for fmt in FORMATS {
        if let Ok(dt) = NaiveDateTime::parse_from_str(s, fmt) {
            return Some(dt);
        }
    }
    None
}

pub(super) fn coerce_date_value(value: &CellValue, date1904: bool) -> Option<NaiveDate> {
    if let Some(n) = to_number(value)
        && let Some(date) = serial_to_excel_date(n, date1904)
    {
        return Some(date);
    }
    if let CellValue::String(s) = value {
        let trimmed = s.trim();
        if let Some(dt) = parse_datetime_string(trimmed) {
            return Some(dt.date());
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
        if let Some(dt) = parse_datetime_string(trimmed) {
            return Some(dt.time().num_seconds_from_midnight() as f64 / SECONDS_PER_DAY);
        }
        if let Some(t) = parse_time_string(trimmed) {
            return Some(t.num_seconds_from_midnight() as f64 / SECONDS_PER_DAY);
        }
    }
    None
}

pub(super) fn weekday_number(weekday: Weekday, return_type: i32) -> Option<i64> {
    let num = match return_type {
        1 => weekday.num_days_from_sunday() as i64 + 1,
        2 => weekday.num_days_from_monday() as i64 + 1,
        3 => weekday.num_days_from_monday() as i64,
        _ => return None,
    };
    Some(num)
}

pub(super) fn weeknum_value(date: NaiveDate, return_type: i32) -> Option<i64> {
    let start_weekday = match return_type {
        1 => Weekday::Sun,
        2 => Weekday::Mon,
        _ => return None,
    };
    let first_day = NaiveDate::from_ymd_opt(date.year(), 1, 1)?;
    let mut week_start = first_day;
    while week_start.weekday() != start_weekday {
        week_start = week_start.checked_sub_signed(Duration::days(1))?;
    }
    let days = (date - week_start).num_days();
    Some(days / 7 + 1)
}

pub(super) fn last_day_of_month(date: NaiveDate) -> Option<NaiveDate> {
    let year = date.year();
    let month = date.month();
    let first_next_month = if month == 12 {
        NaiveDate::from_ymd_opt(year + 1, 1, 1)?
    } else {
        NaiveDate::from_ymd_opt(year, month + 1, 1)?
    };
    first_next_month.checked_sub_signed(Duration::days(1))
}

pub(super) fn add_months(date: NaiveDate, months: i32) -> Option<NaiveDate> {
    let mut year = date.year();
    let mut month_index = (date.month0() as i32).checked_add(months)?;

    year += month_index.div_euclid(12);
    month_index = month_index.rem_euclid(12);
    let month = (month_index + 1) as u32;

    let day = date.day();
    let mut result = NaiveDate::from_ymd_opt(year, month, day);
    if result.is_none() {
        // Clamp to last valid day of target month.
        let last = last_day_of_month(NaiveDate::from_ymd_opt(year, month, 1)?)?;
        result = Some(last);
    }
    result
}

pub(super) fn collect_holiday_dates(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    expr: &Expr,
) -> Result<Vec<NaiveDate>> {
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

pub(super) fn is_business_day(
    date: NaiveDate,
    holidays: &[NaiveDate],
    weekend: &WeekendConfig,
) -> bool {
    if weekend.is_weekend(date.weekday()) {
        return false;
    }
    !holidays.contains(&date)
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
                1 => matches!(weekday, Weekday::Sat | Weekday::Sun),
                2 => matches!(weekday, Weekday::Sun | Weekday::Mon),
                3 => matches!(weekday, Weekday::Mon | Weekday::Tue),
                4 => matches!(weekday, Weekday::Tue | Weekday::Wed),
                5 => matches!(weekday, Weekday::Wed | Weekday::Thu),
                6 => matches!(weekday, Weekday::Thu | Weekday::Fri),
                7 => matches!(weekday, Weekday::Fri | Weekday::Sat),
                11 => matches!(weekday, Weekday::Sun),
                12 => matches!(weekday, Weekday::Mon),
                13 => matches!(weekday, Weekday::Tue),
                14 => matches!(weekday, Weekday::Wed),
                15 => matches!(weekday, Weekday::Thu),
                16 => matches!(weekday, Weekday::Fri),
                17 => matches!(weekday, Weekday::Sat),
                _ => matches!(weekday, Weekday::Sat | Weekday::Sun), // Default
            },
            WeekendConfig::Pattern(p) => {
                if p.len() != 7 {
                    return matches!(weekday, Weekday::Sat | Weekday::Sun);
                }
                let idx = match weekday {
                    Weekday::Mon => 0,
                    Weekday::Tue => 1,
                    Weekday::Wed => 2,
                    Weekday::Thu => 3,
                    Weekday::Fri => 4,
                    Weekday::Sat => 5,
                    Weekday::Sun => 6,
                };
                p.as_bytes().get(idx) == Some(&b'1')
            },
        }
    }
}

pub(super) fn workday_core(
    start: NaiveDate,
    days: i64,
    holidays: &[NaiveDate],
    weekend: &WeekendConfig,
) -> Option<NaiveDate> {
    if days == 0 {
        return Some(start);
    }

    let step = if days > 0 { 1 } else { -1 };
    // Even with no weekends an offset larger than the full workbook
    // calendar can never yield a date. Reject it before walking the range.
    let mut remaining = days.unsigned_abs();
    if remaining > 2_958_465 {
        return None;
    }
    let mut date = start;

    while remaining > 0 {
        date = date.checked_add_signed(Duration::days(step))?;
        if is_business_day(date, holidays, weekend) {
            remaining -= 1;
        }
    }

    Some(date)
}

pub(super) fn networkdays_core(
    start: NaiveDate,
    end: NaiveDate,
    holidays: &[NaiveDate],
    weekend: &WeekendConfig,
) -> i64 {
    let (mut from, to, sign) = if start <= end {
        (start, end, 1)
    } else {
        (end, start, -1)
    };

    let mut count = 0i64;
    while from <= to {
        if is_business_day(from, holidays, weekend) {
            count += 1;
        }
        from = match from.checked_add_signed(Duration::days(1)) {
            Some(d) => d,
            None => break,
        };
    }

    count * sign
}
