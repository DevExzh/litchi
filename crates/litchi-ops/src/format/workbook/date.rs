//! Display formats for explicitly typed spreadsheet dates.
use crate::import;

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum DateFormat {
    Date,
    Time,
    DateTime,
    #[cfg(any(feature = "xls", feature = "xlsb", feature = "xlsx"))]
    LastSecond,
}

impl DateFormat {
    pub(crate) fn calendar(time: bool) -> Self {
        if time { Self::DateTime } else { Self::Date }
    }

    #[cfg(any(feature = "xls", feature = "xlsb", feature = "xlsx"))]
    pub(crate) fn excel_calendar(text: &str, time: bool) -> Self {
        // Whole seconds round the last milliseconds beyond Excel's calendar.
        if time
            && text.starts_with("9999-12-31")
            && text.get(11..).is_some_and(|v| v.starts_with("23:59:59."))
        {
            Self::LastSecond
        } else {
            Self::calendar(time)
        }
    }

    #[cfg(any(feature = "xls", feature = "xlsb", feature = "xlsx"))]
    pub(crate) fn number(serial: f64) -> Self {
        if serial > 0.0 && serial < 1.0 {
            Self::Time
        } else {
            Self::calendar(serial.fract() != 0.0)
        }
    }

    pub(crate) fn code(self) -> &'static str {
        match self {
            Self::Date => "yyyy-mm-dd",
            Self::Time => "hh:mm:ss",
            Self::DateTime => "yyyy-mm-dd hh:mm:ss",
            #[cfg(any(feature = "xls", feature = "xlsb", feature = "xlsx"))]
            Self::LastSecond => "yyyy-mm-dd hh:mm:ss.000",
        }
    }
    #[cfg(any(feature = "xlsx", feature = "xlsb"))]
    pub(crate) fn default_for(self, current: &str) -> Option<&'static str> {
        current
            .eq_ignore_ascii_case("General")
            .then_some(self.code())
    }

    /// A retype can encounter all three kinds after range admission.
    #[cfg(any(feature = "xlsx", feature = "xlsb"))]
    pub(crate) fn staged_bytes(kind: Option<Self>) -> usize {
        kind.unwrap_or(Self::LastSecond).code().len()
    }
}

/// Excel accepts UTC but cannot open an ISO cell with a numeric offset.
pub(crate) fn input<'a>(text: &'a str, key: &str) -> crate::Result<std::borrow::Cow<'a, str>> {
    let text = litchi_sheet::number_format::iso::padded(text.trim());
    if text.len() > 19
        && !text.ends_with(['Z', 'z'])
        && litchi_core::metadata::OffsetDateTime::parse(&text).is_some_and(|v| v.local.second < 60)
    {
        return Err(crate::Error::new(crate::Code::UnsupportedProperty,
            "a cell date cannot store a numeric time zone offset. Give the local time without the zone")
            .with_property_wire(key));
    }
    Ok(text)
}

/// Short ISO clocks omit whole seconds.
pub(crate) fn clock(text: &str) -> Option<f64> {
    if text.len() == 5 {
        let mut value = *b"00:00:00";
        value[..5].copy_from_slice(text.as_bytes());
        import::clock_seconds(&value)
    } else {
        import::clock_seconds(text.as_bytes())
    }
}

/// A clock has no calendar day. Midnight and the first day of a 1904
/// workbook can both have serial zero, but need different formats.
#[cfg(any(feature = "xls", feature = "xlsb", feature = "ods"))]
pub(crate) fn parse(text: &str) -> Option<(DateFormat, Option<i64>, f64)> {
    if let Some((days, seconds, time)) = import::date(text) {
        Some((DateFormat::calendar(time), Some(days), seconds))
    } else {
        Some((DateFormat::Time, None, clock(text)?))
    }
}

#[cfg(any(feature = "xls", feature = "xlsb"))]
pub(crate) fn serial(text: &str, date1904: bool) -> Option<(DateFormat, Option<f64>)> {
    let (format, day, seconds) = parse(text)?;
    let format = if format == DateFormat::DateTime {
        DateFormat::excel_calendar(text, true)
    } else {
        format
    };
    let serial = match day {
        Some(day) => import::serial(day, seconds, date1904),
        None => Some(seconds / 86_400.0),
    };
    Some((format, serial))
}

/// The duration stored alongside an ODF clock's displayed digits.
#[cfg(feature = "ods")]
pub(crate) fn duration(iso: &str) -> String {
    let seconds = iso.get(6..).unwrap_or("00");
    format!("PT{}H{}M{seconds}S", &iso[..2], &iso[3..5])
}
