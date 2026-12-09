//! Calendar serials of stored ISO spreadsheet dates.
const SECONDS_PER_DAY: f64 = 86_400.0;
/// Days from 1970-01-01 to the proleptic Gregorian date.
fn days_from_civil(year: i64, month: i64, day: i64) -> i64 {
    let year = if month <= 2 { year - 1 } else { year };
    let era = year.div_euclid(400);
    let year_of_era = year - era * 400;
    let month_index = (month + 9) % 12;
    let day_of_year = (153 * month_index + 2) / 5 + day - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era * 146_097 + day_of_era - 719_468
}

/// The day number of 1899-12-30, the ODF default null date.
#[cfg(feature = "ods")]
pub(super) const DEFAULT_NULL_DATE: i64 = -25_569;

/// `lexical` without a trailing time-zone designator (`Z`, `+hh:mm`,
/// `-hh:mm`): the wall-clock date and time as written.
pub(super) fn strip_zone(lexical: &str) -> &str {
    if let Some(rest) = lexical.strip_suffix('Z') {
        return rest;
    }
    let bytes = lexical.as_bytes();
    if bytes.len() > 6 {
        let sign = bytes[bytes.len() - 6];
        let zone = &bytes[bytes.len() - 5..];
        if (sign == b'+' || sign == b'-')
            && zone[2] == b':'
            && zone.iter().copied().filter(u8::is_ascii_digit).count() == 4
        {
            return &lexical[..lexical.len() - 6];
        }
    }
    lexical
}

/// The day number of a `YYYY-MM-DD` date.
pub(super) fn civil_days(date: &str) -> Option<i64> {
    let mut parts = date.splitn(3, '-');
    let year: i64 = parts.next()?.parse().ok()?;
    if !(0..=9999).contains(&year) {
        return None;
    }
    let month: i64 = parts.next()?.parse().ok()?;
    let day: i64 = parts.next()?.parse().ok()?;
    if !(1..=12).contains(&month) || !(1..=31).contains(&day) {
        return None;
    }
    Some(days_from_civil(year, month, day))
}

/// The serial of an `xsd:date` or `xsd:dateTime` lexical value counted
/// from the day number `epoch`; `None` when it does not parse. A
/// time-zone designator is ignored: the value is the wall-clock date and
/// time as written.
pub(crate) fn date_serial(lexical: &str, epoch: i64) -> Option<f64> {
    let lexical = strip_zone(lexical);
    let (date, time) = match lexical.split_once('T') {
        Some((date, time)) => (date, Some(time)),
        None => (lexical, None),
    };
    let days = civil_days(date)? - epoch;
    let seconds = match time {
        Some(time) => {
            let mut fields = time.splitn(3, ':');
            let hours: f64 = fields.next()?.parse().ok()?;
            let minutes: f64 = fields.next()?.parse().ok()?;
            let seconds: f64 = fields
                .next()
                .map_or(Some(0.0), |field| field.parse().ok())?;
            hours * 3_600.0 + minutes * 60.0 + seconds
        },
        None => 0.0,
    };
    Some(days as f64 + seconds / SECONDS_PER_DAY)
}
