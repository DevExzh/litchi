//! Small XML codecs used by the semantic authoring layer.

use litchi_core::xml::escape_xml;

/// A lone interior space can be literal unless the surrounding controls
/// would leave a whitespace-only XML text node between two tags.
pub(crate) fn literal_space(text: &str, at: usize) -> bool {
    let bytes = text.as_bytes();
    at > 0
        && at + 1 < bytes.len()
        && !(matches!(bytes[at - 1], b'\t' | b'\r') && matches!(bytes[at + 1], b'\t' | b'\r'))
}

fn encode_text_content(text: &str) -> String {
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

/// Keep whitespace-only property values explicit in compact XML.
pub(super) fn metadata_text(text: &str) -> String {
    if text
        .bytes()
        .all(|b| matches!(b, b' ' | b'\t' | b'\r' | b'\n'))
    {
        text.bytes()
            .map(|byte| match byte {
                b' ' => "&#32;",
                b'\t' => "&#9;",
                b'\r' => "&#13;",
                _ => "&#10;",
            })
            .collect()
    } else {
        escape_xml(text)
    }
}

pub(crate) fn generate_text_paragraphs(text: &str, style_name: Option<&str>) -> String {
    let escaped_style = style_name.map(escape_xml);
    let mut output = String::with_capacity(text.len() + 32);
    for paragraph in text.split('\n') {
        output.push_str("<text:p");
        if let Some(style) = escaped_style.as_deref() {
            output.push_str(r" text:style-name=");
            output.push('"');
            output.push_str(style);
            output.push('"');
        }
        output.push('>');
        output.push_str(&encode_text_content(paragraph));
        output.push_str("</text:p>");
    }
    output
}

pub(super) fn push_optional_attribute(output: &mut String, name: &str, value: Option<&str>) {
    if let Some(text) = value {
        output.push(' ');
        output.push_str(name);
        output.push_str("=\"");
        output.push_str(&escape_xml(text));
        output.push('"');
    }
}
