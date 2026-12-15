//! Worksheet print settings shared by the Excel formats.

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

    /// Whether a string can be authored as an Excel header or footer.
    ///
    /// [MS-XLSB] 2.5.73 limits the encoded length to 255 UTF-16 units.
    /// Picture fields need a separate drawing and escaped SpreadsheetML
    /// character sequences would be decoded as different text by Excel.
    #[must_use]
    pub fn valid_text(value: &str) -> bool {
        if value.encode_utf16().take(256).count() > 255
            || value
                .chars()
                .any(|c| c < ' ' || matches!(c, '\u{fffe}' | '\u{ffff}'))
            || value.as_bytes().windows(7).any(|w| {
                w[0] == b'_'
                    && matches!(w[1], b'x' | b'X')
                    && w[6] == b'_'
                    && w[2..6].iter().all(u8::is_ascii_hexdigit)
            })
        {
            return false;
        }
        let mut chars = value.chars();
        while let Some(c) = chars.next() {
            if c == '&' && matches!(chars.next(), Some('G' | 'g')) {
                return false;
            }
        }
        true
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
        for invalid in ["&G", "&&&G", "a\0", "_x0041_", "\u{ffff}"] {
            assert!(!Settings::valid_text(invalid));
        }
    }
}
