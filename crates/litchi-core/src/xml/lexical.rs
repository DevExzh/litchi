//! XML 1.0 Fifth Edition character and name productions.

/// Whether a Unicode scalar is allowed by the XML 1.0 `Char` production.
#[inline]
#[must_use]
pub const fn is_xml_char(c: char) -> bool {
    // A Rust char already excludes surrogates and values above U+10FFFF.
    if c < ' ' {
        matches!(c, '\t' | '\n' | '\r')
    } else {
        !matches!(c, '\u{fffe}' | '\u{ffff}')
    }
}

/// Whether every scalar in a string is permitted in XML 1.0.
#[inline]
#[must_use]
pub fn is_xml_text(value: &str) -> bool {
    // In UTF-8 only ASCII controls and sequences starting with EF (U+FFFE
    // and U+FFFF) can be illegal. Check ordinary runs a block at a time.
    let mut rest = value.as_bytes();
    while let Some((block, tail)) = rest.split_first_chunk::<16>() {
        if block
            .iter()
            .fold(0u8, |flags, &b| flags | u8::from(b < 0x20 || b == 0xef))
            != 0
        {
            return value.chars().all(is_xml_char);
        }
        rest = tail;
    }
    if rest.iter().any(|&b| b < 0x20 || b == 0xef) {
        return value.chars().all(is_xml_char);
    }
    true
}

/// Whether a character can begin a namespace prefix or local name.
#[inline]
#[must_use]
pub fn is_ncname_start(c: char) -> bool {
    if c.is_ascii() {
        c == '_' || c.is_ascii_alphabetic()
    } else {
        non_ascii_start(c)
    }
}

fn non_ascii_start(c: char) -> bool {
    matches!(c,
        '\u{C0}'..='\u{D6}' | '\u{D8}'..='\u{F6}' | '\u{F8}'..='\u{2FF}'
        | '\u{370}'..='\u{37D}' | '\u{37F}'..='\u{1FFF}' | '\u{200C}'..='\u{200D}'
        | '\u{2070}'..='\u{218F}' | '\u{2C00}'..='\u{2FEF}' | '\u{3001}'..='\u{D7FF}'
        | '\u{F900}'..='\u{FDCF}' | '\u{FDF0}'..='\u{FFFD}' | '\u{10000}'..='\u{EFFFF}')
}

fn is_name_mark(c: char) -> bool {
    matches!(c, '\u{B7}' | '\u{300}'..='\u{36F}' | '\u{203F}'..='\u{2040}')
}

/// Whether a character may follow the first character of an XML `NCName`.
#[inline]
#[must_use]
pub fn is_ncname_char(c: char) -> bool {
    if c.is_ascii() {
        c.is_ascii_alphanumeric() || matches!(c, '_' | '-' | '.')
    } else {
        non_ascii_start(c) || is_name_mark(c)
    }
}

/// Whether a string is an XML `NCName` (a name without a colon).
#[inline]
#[must_use]
pub fn is_ncname(value: &str) -> bool {
    let mut chars = value.chars();
    chars.next().is_some_and(is_ncname_start) && chars.all(is_ncname_char)
}

/// Whether a string is an XML `Name`, which permits colons in any position.
#[inline]
#[must_use]
pub fn is_xml_name(value: &str) -> bool {
    let mut chars = value.chars();
    chars.next().is_some_and(|c| c == ':' || is_ncname_start(c))
        && chars.all(|c| c == ':' || is_ncname_char(c))
}

/// Check an identifier whose letters and digits follow Unicode properties.
/// Some readers use this grammar instead of the XML name ranges.
#[inline]
#[must_use]
pub fn is_alphanumeric_name(value: &str) -> bool {
    alphanumeric_name(value, false)
}

/// As for [`is_alphanumeric_name`], also allowing the XML continuation marks.
#[inline]
#[must_use]
pub fn is_alphanumeric_name_with_marks(value: &str) -> bool {
    alphanumeric_name(value, true)
}

fn alphanumeric_name(value: &str, marks: bool) -> bool {
    let mut chars = value.chars();
    chars.next().is_some_and(|c| c == '_' || c.is_alphabetic())
        && chars.all(|c| {
            matches!(c, '_' | '-' | '.') || c.is_alphanumeric() || (marks && is_name_mark(c))
        })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn xml_character_boundaries() {
        for c in [
            '\t',
            '\n',
            '\r',
            ' ',
            '\u{d7ff}',
            '\u{e000}',
            '\u{fffd}',
            '\u{10ffff}',
        ] {
            assert!(is_xml_char(c), "{c:?}");
        }
        for c in ['\0', '\u{b}', '\u{1f}', '\u{fffe}', '\u{ffff}'] {
            assert!(!is_xml_char(c), "{c:?}");
        }
    }

    #[test]
    fn text_checks_controls_and_noncharacters_across_block_boundaries() {
        for padding in 0..=32 {
            for c in [
                '\t', '\n', '\r', '\u{1f}', '\u{fffd}', '\u{fffe}', '\u{ffff}', '😀',
            ] {
                let text = format!("{}{c}尾", "x".repeat(padding));
                assert_eq!(is_xml_text(&text), is_xml_char(c), "{text:?}");
            }
        }
    }

    #[test]
    fn alphanumeric_identifiers_have_their_own_unicode_domain() {
        assert!(is_alphanumeric_name("ª-0"));
        assert!(!is_ncname("ª-0"));
        assert!(is_ncname("😀"));
        assert!(!is_alphanumeric_name_with_marks("😀"));
        assert!(is_alphanumeric_name_with_marks("A\u{300}"));
        assert!(!is_alphanumeric_name("A\u{300}"));
    }

    #[test]
    fn name_start_and_continuation_differ() {
        for name in ["_0", "文-字", "a\u{300}.\u{b7}\u{2040}", "\u{effff}"] {
            assert!(is_ncname(name), "{name:?}");
        }
        for name in ["", "0", "\u{300}", "\u{b7}", "\u{37e}", "\u{f0000}", "a:b"] {
            assert!(!is_ncname(name), "{name:?}");
        }
        assert!(is_xml_name(":a:b"));
    }
}
