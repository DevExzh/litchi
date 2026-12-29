//! Excel-compatible ISO dates for new worksheet values.
use super::{Date, Result, invalid};

impl Date {
    /// Keep producer spellings readable, but only write ISO forms Excel opens.
    pub(crate) fn excel_text(&self) -> Result<std::borrow::Cow<'_, str>> {
        let text = litchi_sheet::number_format::iso::padded(self.as_str());
        let b = text.as_bytes();
        if !b.first().is_some_and(u8::is_ascii_digit)
            || b.iter().any(u8::is_ascii_whitespace)
            || b.get(4) != Some(&b'-')
            || b.get(7) != Some(&b'-')
            || (b.len() != 10
                && (b.get(10) != Some(&b'T')
                    || b.get(13) != Some(&b':')
                    || b.get(16) != Some(&b':')
                    || b.get(17..19).is_none_or(|s| s == b"60")))
        {
            return Err(invalid("invalid Excel calendar date or time"));
        }
        if text
            .get(19..)
            .is_some_and(|tail| tail.contains(['+', '-', '−']))
        {
            return Err(invalid(
                "give the local time without a numeric time zone offset",
            ));
        }
        Ok(text)
    }
}
