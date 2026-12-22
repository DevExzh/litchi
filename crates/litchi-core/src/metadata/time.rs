//! Wire grammar shared by the document date codecs.

use super::{Timestamp, TimestampError};
use jiff::{SignedDuration, civil::DateTime, tz::Offset};
use serde::{Deserialize, Deserializer, Serialize, Serializer};
use std::fmt;

/// Calendar fields, including leap seconds and years outside Jiff's range.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct WallTime {
    pub year: i32,
    pub month: i8,
    pub day: i8,
    pub hour: i8,
    pub minute: i8,
    pub second: i8,
    pub nanosecond: i32,
}

impl From<DateTime> for WallTime {
    fn from(dt: DateTime) -> Self {
        Self {
            year: dt.year().into(),
            month: dt.month(),
            day: dt.day(),
            hour: dt.hour(),
            minute: dt.minute(),
            second: dt.second(),
            nanosecond: dt.subsec_nanosecond(),
        }
    }
}

impl WallTime {
    /// The civil time, if representable without losing a leap second or year.
    pub fn civil(self) -> Option<DateTime> {
        self.in_year(self.year.try_into().ok()?)
    }

    fn in_year(self, year: i16) -> Option<DateTime> {
        DateTime::new(
            year,
            self.month,
            self.day,
            self.hour,
            self.minute,
            self.second,
            self.nanosecond,
        )
        .ok()
    }

    // Gregorian dates repeat every 400 years. Apply offsets in a complete
    // interior cycle so a crossing at either civil boundary is lossless.

    fn cycle(self) -> Option<(DateTime, i32)> {
        if !(-262143..=262142).contains(&self.year) {
            return None;
        }
        let year = self.year.rem_euclid(400) as i16;
        let clock = Self {
            second: if self.second == 60 { 59 } else { self.second },
            ..self
        };
        Some((clock.in_year(year)?, self.year - i32::from(year)))
    }

    /// Check a Gregorian calendar day, including extended years.
    pub fn valid_date(year: i32, month: u32, day: u32) -> bool {
        (-262143..=262142).contains(&year)
            && month <= 12
            && day <= 31
            && jiff::civil::Date::new(year.rem_euclid(400) as i16, month as i8, day as i8).is_ok()
    }

    /// Midnight on a calendar date, without a zone.
    pub fn date(text: &str) -> Option<Self> {
        let mut input = Input::new(text, Grammar::Local);
        let clock = input.date()?;
        (input.text.is_empty() && clock.cycle().is_some()).then_some(clock)
    }

    /// A checked wall-clock reading with no implied offset.
    pub fn unzoned(self) -> Option<Timestamp> {
        if let Some(dt) = self.civil() {
            return Some(Timestamp::Unzoned(dt));
        }
        self.cycle()?;
        Some(Timestamp::Extended {
            clock: self,
            utc: false,
        })
    }

    /// Seconds since midnight at the Unix epoch, treating this reading as UTC.
    /// A leap second shares its whole-second count with the preceding second.
    pub fn unix_seconds(self) -> Option<i64> {
        let (dt, shift) = self.cycle()?;
        let seconds = dt.duration_since(jiff::civil::date(1970, 1, 1).at(0, 0, 0, 0));
        Some(
            seconds.as_nanos().div_euclid(1_000_000_000) as i64
                + i64::from(shift / 400) * 146097 * 86400,
        )
    }
}

impl fmt::Display for WallTime {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        if !(0..=9999).contains(&self.year) {
            write!(f, "{:+05}", self.year)?;
        } else {
            write!(f, "{:04}", self.year)?;
        }
        write!(
            f,
            "-{:02}-{:02}T{:02}:{:02}:{:02}",
            self.month, self.day, self.hour, self.minute, self.second
        )?;
        let ns = self.nanosecond;
        if ns != 0 && f.precision() != Some(0) {
            if ns % 1_000_000 == 0 {
                write!(f, ".{:03}", ns / 1_000_000)?;
            } else if ns % 1000 == 0 {
                write!(f, ".{:06}", ns / 1000)?;
            } else {
                write!(f, ".{ns:09}")?;
            }
        }
        Ok(())
    }
}

/// A local clock and the fixed UTC offset specified by its producer.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct OffsetDateTime {
    pub local: WallTime,
    pub offset: Offset,
}

impl OffsetDateTime {
    /// Read an RFC 3339 value without discarding the original offset.
    pub fn parse(text: &str) -> Option<Self> {
        let (local, offset) = Input::new(text, Grammar::Instant).datetime()?;
        Some(Self {
            local,
            offset: offset?,
        })
    }

    /// Normalize the clock to UTC, preserving leap seconds.
    pub fn timestamp(self) -> Option<Timestamp> {
        if let Some(dt) = self.local.civil()
            && let Ok(ts) = self.offset.to_timestamp(dt)
        {
            return Some(Timestamp::Utc(ts));
        }
        let (dt, shift) = self.local.cycle()?;
        let dt = dt
            .checked_sub(SignedDuration::from_secs(self.offset.seconds().into()))
            .ok()?;
        let mut clock = WallTime::from(dt);
        clock.year += shift;
        if self.local.second == 60 {
            clock.second = 60;
        }
        clock.cycle()?;
        Some(Timestamp::Extended { clock, utc: true })
    }
}

impl Timestamp {
    /// Return all calendar fields, in UTC for an instant.
    pub fn clock(self) -> WallTime {
        match self {
            Self::Utc(ts) => Offset::UTC.to_datetime(ts).into(),
            Self::Unzoned(dt) => dt.into(),
            Self::Extended { clock, .. } => clock,
        }
    }

    /// Whether the producer specified an instant.
    pub fn is_utc(self) -> bool {
        matches!(self, Self::Utc(_) | Self::Extended { utc: true, .. })
    }

    /// The instant for elapsed-time arithmetic, counting a leap second as
    /// the additional second after 59. Returns `None` outside the instant range.
    pub fn to_instant(self) -> Option<jiff::Timestamp> {
        if let Self::Utc(ts) = self {
            return Some(ts);
        }
        if !self.is_utc() {
            return None;
        }
        let clock = self.clock();
        jiff::Timestamp::new(
            clock.unix_seconds()? + i64::from(clock.second == 60),
            clock.nanosecond,
        )
        .ok()
    }

    /// Interpret a zone-less value as UTC.
    pub fn assume_utc(self) -> Self {
        if let Self::Unzoned(dt) = self
            && let Ok(ts) = Offset::UTC.to_timestamp(dt)
        {
            return Self::Utc(ts);
        }
        if self.is_utc() {
            self
        } else {
            Self::Extended {
                clock: self.clock(),
                utc: true,
            }
        }
    }

    /// Read an RFC 3339 instant or local ISO date-time without trimming.
    pub fn parse_exact(text: &str) -> Option<Self> {
        if let Some(zoned) = OffsetDateTime::parse(text) {
            return zoned.timestamp();
        }
        Input::new(text, Grammar::Local).datetime()?.0.unzoned()
    }
}

impl fmt::Display for Timestamp {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        self.clock().fmt(f)?;
        if self.is_utc() {
            f.write_str("Z")?;
        }
        Ok(())
    }
}

impl Serialize for Timestamp {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        serializer.collect_str(self)
    }
}

impl<'de> Deserialize<'de> for Timestamp {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        let text = String::deserialize(deserializer)?;
        // An instant has precedence over the zone-less grammar.
        Input::new(&text, Grammar::JsonInstant)
            .datetime()
            .and_then(|(local, offset)| {
                OffsetDateTime {
                    local,
                    offset: offset?,
                }
                .timestamp()
            })
            .or_else(|| {
                Input::new(&text, Grammar::JsonLocal)
                    .datetime()?
                    .0
                    .unzoned()
            })
            .ok_or_else(|| serde::de::Error::custom(TimestampError(text)))
    }
}

// JSON historically accepts unpadded fields, spaces and compact offsets.
// File codecs require padded RFC 3339 instants and an uppercase T locally.
#[derive(Clone, Copy, PartialEq)]
enum Grammar {
    Instant,
    Local,
    JsonInstant,
    JsonLocal,
}

struct Input<'a> {
    text: &'a str,
    grammar: Grammar,
}

impl<'a> Input<'a> {
    fn new(text: &'a str, grammar: Grammar) -> Self {
        Self { text, grammar }
    }

    fn number(&mut self, width: usize) -> Option<i32> {
        if self.grammar != Grammar::Instant {
            self.text = self.text.trim_start();
        }
        let n = self
            .text
            .bytes()
            .take(width)
            .take_while(u8::is_ascii_digit)
            .count();
        if self.grammar == Grammar::Instant && n != width {
            return None;
        }
        let (number, rest) = self.text.split_at(n);
        self.text = rest;
        number.parse().ok()
    }

    fn separator(&mut self, c: char) -> Option<()> {
        if matches!(self.grammar, Grammar::JsonLocal | Grammar::JsonInstant) {
            self.text = self.text.trim_start();
        }
        self.text = self.text.strip_prefix(c)?;
        Some(())
    }

    fn date(&mut self) -> Option<WallTime> {
        if self.grammar != Grammar::Instant {
            self.text = self.text.trim_start();
        }
        let year = if self.grammar != Grammar::Instant && self.text.starts_with(['+', '-']) {
            let sign = if self.text.starts_with('-') { -1 } else { 1 };
            self.text = &self.text[1..];
            if !self.text.as_bytes().first()?.is_ascii_digit() {
                return None;
            }
            sign * self.number(usize::MAX)?
        } else {
            self.number(4)?
        };
        self.separator('-')?;
        let month = self.number(2)? as i8;
        self.separator('-')?;
        let day = self.number(2)? as i8;
        Some(WallTime {
            year,
            month,
            day,
            hour: 0,
            minute: 0,
            second: 0,
            nanosecond: 0,
        })
    }

    fn datetime(mut self) -> Option<(WallTime, Option<Offset>)> {
        let mut clock = self.date()?;
        let local = matches!(self.grammar, Grammar::Local | Grammar::JsonLocal);
        if local {
            self.separator('T')?;
        } else {
            self.text = self.text.strip_prefix(['t', 'T', ' '])?;
        }
        clock.hour = self.number(2)? as i8;
        self.separator(':')?;
        clock.minute = self.number(2)? as i8;
        self.separator(':')?;
        clock.second = self.number(2)? as i8;
        if let Some(digits) = self.text.strip_prefix('.') {
            let n = digits.bytes().take_while(u8::is_ascii_digit).count();
            let len = n.min(9);
            clock.nanosecond = digits[..len].parse::<i32>().ok()? * 10i32.pow(9 - len as u32);
            self.text = &digits[n..];
        }
        if matches!(self.grammar, Grammar::JsonLocal | Grammar::JsonInstant) {
            self.text = self.text.trim();
        }
        let offset = if self.text.is_empty() && local {
            None
        } else if !local {
            Some(self.offset()?)
        } else {
            return None;
        };
        clock.cycle()?;
        Some((clock, offset))
    }

    fn offset(self) -> Option<Offset> {
        if self.text.eq_ignore_ascii_case("Z")
            || (self.grammar == Grammar::JsonInstant && self.text.eq_ignore_ascii_case("UTC"))
        {
            return Some(Offset::UTC);
        }
        let sign = match self.text.chars().next()? {
            '+' => 1,
            '-' | '−' => -1,
            _ => return None,
        };
        let text = self.text.strip_prefix(['+', '-', '−'])?;
        let (hours, rest) = text.split_at_checked(2)?;
        let mins = if matches!(self.grammar, Grammar::JsonLocal | Grammar::JsonInstant) {
            rest.trim_start_matches(|c: char| c == ':' || c.is_whitespace())
        } else {
            rest.strip_prefix(':')?
        };
        if mins.len() != 2
            || !hours
                .bytes()
                .chain(mins.bytes())
                .all(|b| b.is_ascii_digit())
        {
            return None;
        }
        let h = hours.parse::<i32>().ok()?;
        let m = mins.parse::<i32>().ok()?;
        if h > 23 || m > 59 {
            return None;
        }
        Offset::from_seconds(sign * (h * 3600 + m * 60)).ok()
    }
}
