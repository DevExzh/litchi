//! Dates for which Excel supplies the year from its clock.

use std::cmp::Ordering;

use litchi_core::sheet::Result;

use super::helpers::{Date, calendar_parts, month};

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) struct MonthDay(i8, i8);

impl MonthDay {
    pub(crate) fn parse(text: &str) -> Option<Self> {
        let (first, second) = text.split_once(['-', '/', ' '])?;
        let day = |s: &str| {
            (s.len() <= 2 && s.bytes().all(|b| b.is_ascii_digit()))
                .then(|| s.parse::<i8>().ok())
                .flatten()
        };
        let (month, day) = match (day(first), day(second)) {
            (Some(m), Some(d)) if !text.contains(' ') => (m, d),
            (None, Some(d)) => (month(first)?, d),
            (Some(d), None) => (month(second)?, d),
            _ => return None,
        };
        Date::new(2000, month, day)?;
        Some(Self(month, day))
    }

    /// A different calendar day cannot be equal in any year. The
    /// workbook's initial year (1900 or 1904) predates Excel itself.
    pub(crate) fn compare(
        self,
        serial: f64,
        date1904: bool,
        equality: bool,
    ) -> Result<Option<Ordering>> {
        let Some((year, month, day)) = calendar_parts(serial, date1904) else {
            return Ok(Some(if serial < 0.0 {
                Ordering::Less
            } else {
                Ordering::Greater
            }));
        };
        if year <= 1904 {
            return Ok(Some(Ordering::Less));
        }
        if equality
            && (serial.fract() != 0.0 || (i64::from(self.0), i64::from(self.1)) != (month, day))
        {
            return Ok(None);
        }
        Err(crate::UNSUPPORTED_FORMULA)
    }
}
