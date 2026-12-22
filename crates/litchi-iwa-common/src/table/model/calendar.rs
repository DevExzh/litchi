//! Calendar text for Apple-epoch cell dates.

use crate::table::cell::value::APPLE_EPOCH_UNIX_OFFSET_SECONDS;
use std::fmt;

/// A calendar reading of an offset from the Apple epoch.
///
/// The subsecond part stays separate until after adding the epoch. A complete
/// Gregorian cycle lets extended years use the same civil math.
pub(super) struct CalendarDate {
    year: i32,
    dt: jiff::civil::DateTime,
}

impl CalendarDate {
    /// The UTC reading of a whole-second and nanosecond offset.
    pub(super) fn from_apple_epoch(seconds: i64, nanos: i64) -> Option<Self> {
        const CYCLE: i64 = 146097 * 86400;
        let whole = seconds.checked_add(APPLE_EPOCH_UNIX_OFFSET_SECONDS as i64)?;
        let whole = whole.checked_add(nanos / 1_000_000_000)?;
        let nanos = nanos % 1_000_000_000;
        let cycles = i32::try_from(whole.div_euclid(CYCLE)).ok()?;
        let stamp = jiff::Timestamp::new(whole.rem_euclid(CYCLE), nanos.try_into().ok()?).ok()?;
        let dt = jiff::tz::Offset::UTC.to_datetime(stamp);
        let year = cycles.checked_mul(400)?.checked_add(dt.year().into())?;
        (-262143..=262142)
            .contains(&year)
            .then_some(Self { year, dt })
    }
}

impl fmt::Display for CalendarDate {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let dt = self.dt;
        if (0..=9999).contains(&self.year) {
            write!(f, "{:04}", self.year)?;
        } else {
            write!(f, "{:+05}", self.year)?;
        }
        write!(f, "-{:02}-{:02}", dt.month(), dt.day())?;
        if dt.time() != jiff::civil::Time::MIN {
            let ns = dt.subsec_nanosecond();
            let precision = if ns == 0 {
                0
            } else if ns % 1000000 == 0 {
                3
            } else if ns % 1000 == 0 {
                6
            } else {
                9
            };
            write!(f, " {:.*}", precision, dt.time())?;
        }
        Ok(())
    }
}
