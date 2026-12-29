//! Calendar days and fractional seconds for delimited input and explicit dates.

/// Parse an ISO 8601 date or date-time: days from 1970-01-01, seconds of
/// the day, and whether a time was present.
pub(crate) fn date(field: &str) -> Option<(i64, f64, bool)> {
    let bytes = field.as_bytes();
    if bytes.len() < 10 || bytes[4] != b'-' || bytes[7] != b'-' {
        return None;
    }
    let year = number_at(bytes, 0, 4)?;
    let month = number_at(bytes, 5, 2)?;
    let day = number_at(bytes, 8, 2)?;
    if !(1..=12).contains(&month) || day == 0 || day > days_in_month(year, month) {
        return None;
    }
    let days = days_from_civil(i64::from(year), month, day);
    if bytes.len() == 10 {
        return Some((days, 0.0, false));
    }
    let mut rest = &bytes[10..];
    if !matches!(rest.first(), Some(b'T' | b' ')) {
        return None;
    }
    rest = &rest[1..];
    if rest.last() == Some(&b'Z') {
        rest = &rest[..rest.len() - 1];
    }
    Some((days, clock_seconds(rest)?, true))
}

pub(crate) fn clock_seconds(rest: &[u8]) -> Option<f64> {
    if rest.len() < 8 || rest[2] != b':' || rest[5] != b':' {
        return None;
    }
    let hour = number_at(rest, 0, 2)?;
    let minute = number_at(rest, 3, 2)?;
    let second = number_at(rest, 6, 2)?;
    if hour > 23 || minute > 59 || second > 59 {
        return None;
    }
    let mut seconds = f64::from(hour * 3600 + minute * 60 + second);
    let fraction = &rest[8..];
    if !fraction.is_empty() {
        let digits = fraction.strip_prefix(b".")?;
        if digits.is_empty() || digits.len() > 9 || !digits.iter().all(u8::is_ascii_digit) {
            return None;
        }
        let text = std::str::from_utf8(digits).ok()?;
        let value: f64 = text.parse().ok()?;
        let scale = 10f64.powi(digits.len() as i32);
        seconds += value / scale;
    }
    Some(seconds)
}

fn number_at(bytes: &[u8], start: usize, len: usize) -> Option<u32> {
    let slice = bytes.get(start..start + len)?;
    slice.iter().try_fold(0u32, |value, byte| {
        byte.is_ascii_digit()
            .then(|| value * 10 + u32::from(byte - b'0'))
    })
}

const fn days_in_month(year: u32, month: u32) -> u32 {
    match month {
        2 if year % 4 == 0 && (year % 100 != 0 || year % 400 == 0) => 29,
        2 => 28,
        4 | 6 | 9 | 11 => 30,
        _ => 31,
    }
}

/// Days from 1970-01-01 in the proleptic Gregorian calendar (Howard
/// Hinnant's `days_from_civil`).
const fn days_from_civil(year: i64, month: u32, day: u32) -> i64 {
    let year = if month <= 2 { year - 1 } else { year };
    let era = if year >= 0 { year } else { year - 399 } / 400;
    let year_of_era = year - era * 400;
    let month = month as i64;
    let shifted = if month > 2 { month - 3 } else { month + 9 };
    let day_of_year = (153 * shifted + 2) / 5 + day as i64 - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era * 146_097 + day_of_era - 719_468
}

pub(super) fn inferred_date(field: &str) -> Option<(i64, f64, bool)> {
    #[cfg(any(feature = "xls", feature = "xlsb", feature = "xlsx", feature = "ods"))]
    if field.as_bytes().get(4) == Some(&b'-') {
        return date(&litchi_sheet::number_format::iso::padded(field));
    }
    date(field)
}
