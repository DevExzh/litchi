//! Inline text in OpenDocument paragraphs.

use litchi_core::xml::escape_xml;

/// A lone interior space can be literal unless the surrounding controls
/// would leave a whitespace-only XML text node between two tags.
pub fn literal_space(text: &str, at: usize) -> bool {
    let bytes = text.as_bytes();
    at > 0
        && at + 1 < bytes.len()
        && !(matches!(bytes[at - 1], b'\t' | b'\r') && matches!(bytes[at + 1], b'\t' | b'\r'))
}

/// Encode text inside a paragraph, with carriage returns as manual breaks.
#[must_use]
pub fn encode_text_content(text: &str) -> String {
    fn flush_plain(output: &mut String, plain: &mut String) {
        if !plain.is_empty() {
            output.push_str(&escape_xml(plain));
            plain.clear();
        }
    }

    let mut output = String::with_capacity(text.len());
    let mut plain = String::new();
    let mut characters = text.char_indices().peekable();
    while let Some((at, character)) = characters.next() {
        match character {
            ' ' => {
                flush_plain(&mut output, &mut plain);
                let mut count = 1usize;
                while characters.next_if(|&(_, c)| c == ' ').is_some() {
                    count += 1;
                }
                if count == 1 && literal_space(text, at) {
                    output.push(' ');
                } else if count == 1 {
                    output.push_str("<text:s/>");
                } else {
                    output.push_str(r#"<text:s text:c=""#);
                    output.push_str(&count.to_string());
                    output.push_str(r#""/>"#);
                }
            },
            '\t' => {
                flush_plain(&mut output, &mut plain);
                output.push_str("<text:tab/>");
            },
            '\r' => {
                flush_plain(&mut output, &mut plain);
                output.push_str("<text:line-break/>");
            },
            _ => plain.push(character),
        }
    }
    flush_plain(&mut output, &mut plain);
    output
}
