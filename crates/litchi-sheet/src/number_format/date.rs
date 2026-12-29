/// Excel serial number from days since 1970-01-01 and seconds since
/// midnight, or `None` for a day before the workbook epoch.
#[must_use]
pub fn serial(days: i64, seconds: f64, date1904: bool) -> Option<f64> {
    // 1899-12-30 and 1904-01-01 as days from 1970-01-01.
    const EXCEL_1900_BASE: i64 = -25_569;
    const EXCEL_1904_BASE: i64 = -24_107;
    // 1900-01-01 and 1900-03-01 as days from 1970-01-01.
    const FIRST_1900: i64 = -25_567;
    const LEAP_BUG: i64 = -25_508;
    let whole = if date1904 {
        let serial = days.checked_sub(EXCEL_1904_BASE)?;
        if serial < 0 {
            return None;
        }
        serial
    } else if days < FIRST_1900 {
        return None;
    } else if days < LEAP_BUG {
        // Excel counts the non-existent 1900-02-29, so January and
        // February 1900 are one day lower than the true day count.
        days - EXCEL_1900_BASE - 1
    } else {
        days.checked_sub(EXCEL_1900_BASE)?
    };
    Some(whole as f64 + seconds / 86_400.0)
}

// Calendar conversion adapted from calamine (MIT License).
pub(crate) fn calendar(serial: u64, date_1904: bool) -> (u64, usize, u64) {
    // Excel shows serial 0 of the 1900 system, and so any time without a
    // date, as the day before 1 January 1900: `1/0/1900`.
    if !date_1904 && serial == 0 {
        return (1900, 1, 0);
    }
    let mut months = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    let mut days = serial;

    if date_1904 {
        days += 111_033;
    } else if days > 365 {
        days += 109_571;
    } else {
        days += 109_572;
    }

    let year_days_400 = days / 146097;
    let mut days = days % 146097;

    let year_days_100;
    if days < 36525 {
        year_days_100 = days / 36525;
        days %= 36525;
    } else {
        year_days_100 = 1 + (days - 36525) / 36524;
        days = (days - 36525) % 36524;
    }

    let year_days_4;
    let mut non_leap_year_block = false;
    if year_days_100 == 0 {
        year_days_4 = days / 1461;
        days %= 1461;
    } else if days < 1460 {
        year_days_4 = days / 1460;
        days %= 1460;
        non_leap_year_block = true;
    } else {
        year_days_4 = 1 + (days - 1460) / 1461;
        days = (days - 1460) % 1461;
    }

    let year_days_1;
    if non_leap_year_block {
        year_days_1 = days / 365;
        days %= 365;
    } else if days < 366 {
        year_days_1 = days / 366;
        days %= 366;
    } else {
        year_days_1 = 1 + (days - 366) / 365;
        days = (days - 366) % 365;
    }

    let year = 1600 + year_days_400 * 400 + year_days_100 * 100 + year_days_4 * 4 + year_days_1;
    days += 1;

    if year.is_multiple_of(4) && (!year.is_multiple_of(100) || year.is_multiple_of(400)) {
        months[1] = 29;
    }

    if !date_1904 && year == 1900 {
        months[1] = 29;
        if serial == 366 {
            days += 1;
        }
    }

    let mut month = 1;
    for month_days in months {
        if days > month_days {
            days -= month_days;
            month += 1;
        } else {
            break;
        }
    }

    (year, month, days)
}

use super::{Token, Write, fmt};

const MONTHS: [&str; 12] = [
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
const DAYS: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];

pub(super) fn write(
    out: &mut impl Write,
    tokens: &[Token<'_>],
    serial: f64,
    date_1904: bool,
) -> fmt::Result {
    if !(0.0..2_958_466.0).contains(&serial) {
        return out.write_str("###");
    }
    let seconds = tokens
        .iter()
        .position(|t| matches!(t, Token::Date('s', _) | Token::Elapsed('s', _)));
    let digits = seconds
        .filter(|i| tokens.get(i + 1) == Some(&Token::Symbol('.')))
        .map_or(0, |i| {
            tokens[i + 2..]
                .iter()
                .take_while(|t| **t == Token::Symbol('0'))
                .count()
                .min(9)
        });
    let scale = 10u64.pow(digits as u32);
    let time = serial.fract() * 86_400.0 * scale as f64;
    let ticks = if seconds.is_some() {
        time.round()
    } else {
        // Removing the date from a serial can leave an exact clock boundary
        // a fraction of one binary64 step low. Preserve whole minutes
        // without rounding away seconds the format leaves undisplayed.
        (time + (serial.next_up() - serial) * 86_400.0).floor()
    } as u64;
    let whole = ticks / scale;
    let day = serial.trunc() as u64 + whole / 86_400;
    let (year, month, date) = calendar(day, date_1904);
    if year > 9999 {
        return out.write_str("###");
    }
    let hour = whole / 3600 % 24;
    let minute = whole / 60 % 60;
    let second = whole % 60;
    let period = tokens.iter().any(|t| matches!(t, Token::Period(_)));
    // Excel counts weekdays from serial 1 as a Sunday, including the
    // nonexistent 29 February 1900 (serial 60), which it treats as a Wednesday.
    let weekday = DAYS[((day + if date_1904 { 5 } else { 6 }) % 7) as usize];
    let mut previous = None;
    let mut i = 0;
    while let Some(&t) = tokens.get(i) {
        match t {
            Token::Date('y', n) if n <= 2 => write!(out, "{:02}", year % 100)?,
            Token::Date('y', _) => write!(out, "{year:04}")?,
            Token::Date('d', 3) => out.write_str(&weekday[..3])?,
            Token::Date('d', n) if n >= 4 => out.write_str(weekday)?,
            Token::Date('d', n) => write!(out, "{date:0n$}")?,
            Token::Date('m', n) => {
                let next = tokens[i + 1..].iter().find(|t| t.is_date());
                if n <= 2 && (previous == Some('h') || matches!(next, Some(Token::Date('s', _)))) {
                    write!(out, "{minute:0n$}")?;
                } else {
                    let name = MONTHS[month - 1];
                    match n {
                        1 | 2 => write!(out, "{month:0n$}")?,
                        3 => out.write_str(&name[..3])?,
                        5 => out.write_str(&name[..1])?,
                        _ => out.write_str(name)?,
                    }
                }
            },
            Token::Date('h', n) => {
                let hours = if period { (hour + 11) % 12 + 1 } else { hour };
                write!(out, "{hours:0width$}", width = n.min(2))?;
            },
            Token::Date('s', n) => write!(out, "{second:0width$}", width = n.min(2))?,
            Token::Elapsed(unit, width) => {
                let total = serial.trunc() as u64 * 86_400 + whole;
                let value = match unit {
                    'h' => total / 3600,
                    'm' => total / 60,
                    _ => total,
                };
                write!(out, "{value:0width$}")?;
            },
            Token::Period(marker) => {
                let (am, pm) = marker.split_once('/').unwrap_or(("AM", "PM"));
                out.write_str(if hour < 12 { am } else { pm })?;
            },
            Token::Symbol('.') if digits > 0 && Some(i) == seconds.map(|s| s + 1) => {
                write!(out, ".{:0digits$}", ticks % scale)?;
                i += digits;
            },
            _ => t.literal(out)?,
        }
        if let Token::Date(c, _) | Token::Elapsed(c, _) = t {
            previous = Some(c)
        }
        i += 1;
    }
    Ok(())
}
