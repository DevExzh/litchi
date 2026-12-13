//! Small XML wire primitives shared by chart record-family writers.

use std::io::Write;

/// Write a chart boolean element using the schema's `0`/`1` lexical form.
#[inline]
pub(super) fn write_bool_element<W: Write>(
    writer: &mut W,
    name: &str,
    value: bool,
) -> std::io::Result<()> {
    write!(
        writer,
        r#"<c:{name} val="{}"/>"#,
        if value { "1" } else { "0" }
    )
}

/// Write a chart text element with XML escaping.
#[inline]
pub(super) fn write_text_element<W: Write>(
    writer: &mut W,
    name: &str,
    value: &str,
) -> std::io::Result<()> {
    write!(writer, "<c:{name}>")?;
    write_escaped_xml(writer, value)?;
    write!(writer, "</c:{name}>")
}

/// Stream an XML-escaped value into the sink without first allocating a
/// second copy of the value.  Chart text and relationship identifiers are
/// caller-owned strings, so materializing their escaped form before the
/// bounded writer sees it would let a large value bypass the selected output
/// and semantic budgets.
#[inline]
pub(super) fn write_escaped_xml<W: Write>(writer: &mut W, value: &str) -> std::io::Result<()> {
    emit_escaped(value, |chunk| writer.write_all(chunk.as_bytes()))
}

/// Escapes a chart string for XML text or an attribute, including the
/// SpreadsheetML `_xHHHH_` representation of characters forbidden in XML.
pub fn escaped_text(value: &str) -> impl std::fmt::Display + '_ {
    struct Escaped<'a>(&'a str);
    impl std::fmt::Display for Escaped<'_> {
        fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
            emit_escaped(self.0, |chunk| f.write_str(chunk))
        }
    }
    Escaped(value)
}

fn emit_escaped<E>(value: &str, mut emit: impl FnMut(&str) -> Result<(), E>) -> Result<(), E> {
    let mut cursor = 0;
    for (index, ch) in value.char_indices() {
        let encoded;
        let replacement = match ch {
            '&' => "&amp;",
            '<' => "&lt;",
            '>' => "&gt;",
            '"' => "&quot;",
            '\'' => "&apos;",
            '\r' => "&#13;",
            '\t' | '\n' => continue,
            '_' if value.as_bytes().get(index + 1..index + 7).is_some_and(|s| {
                s[0] == b'x' && s[1..5].iter().all(u8::is_ascii_hexdigit) && s[5] == b'_'
            }) =>
            {
                "_x005F_"
            },
            c if c < ' ' || matches!(c, '\u{fffe}' | '\u{ffff}') => {
                encoded = format!("_x{:04X}_", u32::from(c));
                &encoded
            },
            _ => continue,
        };
        emit(&value[cursor..index])?;
        emit(replacement)?;
        cursor = index + ch.len_utf8();
    }
    emit(&value[cursor..])
}

/// Append an already validated `DrawingML` fragment without reformatting it.
#[inline]
pub(super) fn write_fragment<W: Write>(writer: &mut W, fragment: &[u8]) -> std::io::Result<()> {
    writer.write_all(fragment)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn control_characters_and_literal_escape_sequences_remain_distinct() {
        let mut bytes = Vec::new();
        write_text_element(&mut bytes, "v", "a\u{1}\t\u{fffe} _x0001_ & <").unwrap();
        assert_eq!(
            bytes,
            b"<c:v>a_x0001_\t_xFFFE_ _x005F_x0001_ &amp; &lt;</c:v>"
        );
    }
}
