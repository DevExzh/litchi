//! Escaping text for the XML of an `OpenDocument` package.

/// Whether XML 1.0 admits `character` in content (XML 1.0, 2.2 `Char`).
pub(crate) const fn is_xml_char(character: char) -> bool {
    matches!(character,
        '\t' | '\n' | '\r' | '\u{20}'..='\u{D7FF}' | '\u{E000}'..='\u{FFFD}' | '\u{10000}'..)
}

/// Appends `text` to `out` escaped for element content or a double- or
/// single-quoted attribute value, leaving out every character XML 1.0 does
/// not admit. Returns whether a character was left out.
pub(crate) fn push_escaped(out: &mut String, text: &str) -> bool {
    let mut dropped = false;
    for character in text.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            character if is_xml_char(character) => out.push(character),
            _ => dropped = true,
        }
    }
    dropped
}

/// Writes character data, retaining significant whitespace in authored XML.
/// Character references keep isolated spaces and line endings unambiguous.
pub(crate) fn push_text(out: &mut String, text: &str) {
    fn plain(out: &mut String, chunk: &str) {
        if chunk.bytes().all(|b| b == b' ') {
            for _ in 0..chunk.len() {
                out.push_str("&#32;");
            }
        } else {
            out.push_str(chunk);
        }
    }
    let mut start = 0;
    for (at, c) in text.char_indices() {
        let escaped = match c {
            '&' => "&amp;",
            '<' => "&lt;",
            '>' => "&gt;",
            '"' => "&quot;",
            '\'' => "&apos;",
            '\r' => "&#13;",
            '\n' => "&#10;",
            '\t' => "&#9;",
            c if !is_xml_char(c) => "",
            _ => continue,
        };
        plain(out, &text[start..at]);
        out.push_str(escaped);
        start = at + c.len_utf8();
    }
    plain(out, &text[start..]);
}

/// Escapes the text of an attribute, including XML-normalized whitespace.
pub(crate) fn push_attribute(out: &mut String, text: &str) -> bool {
    use std::fmt::Write as _;
    let mut dropped = false;
    for chunk in text.split_inclusive(['\n', '\r', '\t']) {
        if let Some(last) = chunk
            .as_bytes()
            .last()
            .filter(|c| matches!(c, b'\n' | b'\r' | b'\t'))
        {
            dropped |= push_escaped(out, &chunk[..chunk.len() - 1]);
            let _ = write!(out, "&#{last};");
        } else {
            dropped |= push_escaped(out, chunk);
        }
    }
    dropped
}

/// Escaped text ready to place between attribute quotes.
pub(crate) fn escaped(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    push_attribute(&mut out, text);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn markup_is_escaped_and_invalid_characters_are_left_out() {
        let mut out = String::new();
        assert!(!push_escaped(&mut out, "a<b>&\"c'\t"));
        assert_eq!(out, "a&lt;b&gt;&amp;&quot;c&apos;\t");
        let mut out = String::new();
        assert!(push_escaped(&mut out, "x\u{1}y\u{FFFE}z"));
        assert_eq!(out, "xyz");
        assert_eq!(escaped("\u{1F600}"), "\u{1F600}");
    }
}
