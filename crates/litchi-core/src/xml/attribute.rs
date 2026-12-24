//! Escaping for double-quoted XML attribute values.

/// Extra entities and whitespace spelling used by an XML producer.
///
/// All variants escape ampersand, less-than and double quote, and preserve
/// tab, line feed and carriage return across attribute normalization.
/// Callers validate XML characters before writing.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct AttributeEscapes {
    greater_than: bool,
    apostrophe: bool,
    decimal: bool,
}

impl AttributeEscapes {
    /// Only required escapes, with hexadecimal whitespace references.
    pub const MINIMAL: Self = Self {
        greater_than: false,
        apostrophe: false,
        decimal: false,
    };
    /// Also escape greater-than.
    pub const WITH_GREATER_THAN: Self = Self {
        greater_than: true,
        ..Self::MINIMAL
    };
    /// Also escape apostrophes.
    pub const WITH_APOSTROPHE: Self = Self {
        apostrophe: true,
        ..Self::MINIMAL
    };
    /// Escape all five predefined XML entities.
    pub const ALL: Self = Self {
        apostrophe: true,
        ..Self::WITH_GREATER_THAN
    };

    /// Use decimal whitespace references (for example, `&#10;`).
    #[must_use]
    pub const fn decimal(self) -> Self {
        Self {
            decimal: true,
            ..self
        }
    }

    #[inline]
    fn replacement(self, byte: u8) -> Option<&'static str> {
        Some(match byte {
            b'&' => "&amp;",
            b'<' => "&lt;",
            b'"' => "&quot;",
            b'>' if self.greater_than => "&gt;",
            b'\'' if self.apostrophe => "&apos;",
            b'\t' if self.decimal => "&#9;",
            b'\t' => "&#x9;",
            b'\n' if self.decimal => "&#10;",
            b'\n' => "&#xA;",
            b'\r' if self.decimal => "&#13;",
            b'\r' => "&#xD;",
            _ => return None,
        })
    }

    /// Append an escaped value without surrounding quotes.
    pub fn write_bytes(self, output: &mut Vec<u8>, value: &str) {
        self.write(value, |piece| output.extend_from_slice(piece.as_bytes()));
    }

    /// Append an escaped value without surrounding quotes.
    pub fn write_string(self, output: &mut String, value: &str) {
        self.write(value, |piece| output.push_str(piece));
    }

    fn write(self, value: &str, mut push: impl FnMut(&str)) {
        let mut start = 0;
        for (i, byte) in value.bytes().enumerate() {
            if let Some(reference) = self.replacement(byte) {
                // Only ASCII bytes match, so both cuts are UTF-8 boundaries.
                push(&value[start..i]);
                push(reference);
                start = i + 1;
            }
        }
        push(&value[start..]);
    }

    /// Emit one scalar or complete reference at a time so bounded writers
    /// report the first character that exceeds their limit.
    #[inline]
    pub fn pieces(self, value: &str) -> impl Iterator<Item = &str> {
        value.char_indices().map(move |(i, c)| {
            self.replacement(value.as_bytes()[i])
                .unwrap_or_else(|| &value[i..i + c.len_utf8()])
        })
    }
}

#[cfg(test)]
mod tests {
    use super::AttributeEscapes as Escapes;

    #[test]
    fn attribute_spelling_and_write_boundaries() {
        let value = "é&<>\"'\t\n\r😀";
        for (style, expected) in [
            (Escapes::MINIMAL, "é&amp;&lt;>&quot;'&#x9;&#xA;&#xD;😀"),
            (
                Escapes::WITH_GREATER_THAN,
                "é&amp;&lt;&gt;&quot;'&#x9;&#xA;&#xD;😀",
            ),
            (
                Escapes::WITH_APOSTROPHE,
                "é&amp;&lt;>&quot;&apos;&#x9;&#xA;&#xD;😀",
            ),
            (
                Escapes::ALL.decimal(),
                "é&amp;&lt;&gt;&quot;&apos;&#9;&#10;&#13;😀",
            ),
        ] {
            let mut bytes = Vec::new();
            style.write_bytes(&mut bytes, value);
            let mut string = String::new();
            style.write_string(&mut string, value);
            assert_eq!(bytes, expected.as_bytes());
            assert_eq!(string, expected);
            assert_eq!(style.pieces(value).collect::<String>(), expected);
            let mut bounded = String::new();
            let result = style.pieces(value).try_for_each(|piece| {
                if bounded.len() + piece.len() > 6 {
                    return Err(bounded.len() + piece.len());
                }
                bounded.push_str(piece);
                Ok(())
            });
            assert_eq!(result, Err(7));
            assert_eq!(bounded, "é");
        }
    }
}
