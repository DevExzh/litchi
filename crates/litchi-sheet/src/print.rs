//! Worksheet print settings shared by the Excel formats.

/// An explicit starting page number in the range shared by Excel formats.
/// Absence of a number leaves pagination automatic.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[repr(transparent)]
pub struct PageNumber(i16);

impl PageNumber {
    pub const MIN: i16 = -32_767;
    pub const MAX: i16 = 32_767;
    pub const ONE: Self = Self(1);

    /// Accept either sign, excluding zero and values outside the common range.
    #[must_use]
    pub const fn new(value: i32) -> Option<Self> {
        if value < Self::MIN as i32 || value == 0 || value > Self::MAX as i32 {
            return None;
        }
        let bytes = value.to_le_bytes();
        Some(Self(i16::from_le_bytes([bytes[0], bytes[1]])))
    }

    /// The page number used by a printed page field.
    #[must_use]
    pub const fn get(self) -> i16 {
        self.0
    }
}

/// Printed page orientation and raw odd-page text, including Excel field codes.
///
/// For partial updates, leave a field absent to preserve its stored value.
/// An empty string clears that section without changing even or first pages.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct Settings {
    /// Landscape when true, portrait when false, absent for printer defaults.
    pub landscape: Option<bool>,
    /// Odd-page header text.
    pub header: Option<String>,
    /// Odd-page footer text.
    pub footer: Option<String>,
}

impl Settings {
    /// Whether an update contains no assignments.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.landscape.is_none() && self.header.is_none() && self.footer.is_none()
    }

    /// Whether all requested fields have their expected values after an edit.
    #[must_use]
    pub fn matches_update(&self, change: &Self) -> bool {
        change.landscape.is_none_or(|v| self.landscape == Some(v))
            && change
                .header
                .as_deref()
                .is_none_or(|s| self.header.as_deref().unwrap_or_default() == s)
            && change
                .footer
                .as_deref()
                .is_none_or(|s| self.footer.as_deref().unwrap_or_default() == s)
    }

    /// Byte ranges of picture fields in a raw header or footer. A doubled
    /// ampersand and text inside a quoted font name are literal.
    pub fn picture_fields(value: &str) -> impl Iterator<Item = std::ops::Range<usize>> + '_ {
        let mut tail = value;
        std::iter::from_fn(move || {
            while let Some(start) = tail.find('&') {
                let pos = value.len() - tail.len() + start;
                tail = &tail[start + 1..];
                if let Some(rest) = tail.strip_prefix('&') {
                    tail = rest;
                } else if let Some(rest) = tail.strip_prefix(['G', 'g']) {
                    tail = rest;
                    return Some(pos..pos + 2);
                } else if let Some(font) = tail.strip_prefix('"')
                    && let Some((_, rest)) = font.split_once('"')
                {
                    tail = rest;
                }
            }
            None
        })
    }

    /// Whether a string can be authored without a linked print drawing.
    #[must_use]
    pub fn valid_text(value: &str) -> bool {
        Self::valid_raw_text(value) && Self::picture_fields(value).next().is_none()
    }

    /// Check the encoded text of an existing section, including picture codes.
    ///
    /// [MS-XLSB] 2.5.73 limits the encoded length to 255 UTF-16 units.
    /// Escaped SpreadsheetML character sequences would be decoded as
    /// different text by Excel.
    #[must_use]
    pub fn valid_raw_text(value: &str) -> bool {
        value.encode_utf16().take(256).count() <= 255
            && !value
                .chars()
                .any(|c| (c < ' ' && c != '\n') || matches!(c, '\u{fffe}' | '\u{ffff}'))
            && !value.as_bytes().windows(7).any(|w| {
                w[0] == b'_'
                    && matches!(w[1], b'x' | b'X')
                    && w[6] == b'_'
                    && w[2..6].iter().all(u8::is_ascii_hexdigit)
            })
    }
}

#[cfg(test)]
mod tests {
    use super::Settings;

    #[test]
    fn header_limits_count_surrogate_pairs_and_distinguish_literal_ampersands() {
        let text = "📝".repeat(127);
        assert!(Settings::valid_text(&format!("{text}x")));
        assert!(!Settings::valid_text(&format!("{text}xy")));
        assert!(Settings::valid_text("&L&&G&C&P / &N"));
        assert!(Settings::valid_text("&COne\nTwo"));
        assert!(Settings::valid_text(r#"&L&"A&G,Regular"City"#));
        let value = "北京&G&&G&&&G";
        assert!(Settings::valid_raw_text(value));
        assert!(!Settings::valid_text(value));
        assert!(!Settings::valid_raw_text("&G\0"));
        assert_eq!(
            Settings::picture_fields(value).collect::<Vec<_>>(),
            [6..8, 13..15]
        );
        for invalid in ["&g", "&G", "&&&G", "a\0", "a\r", "_x0041_", "\u{ffff}"] {
            assert!(!Settings::valid_text(invalid));
        }
    }
}
