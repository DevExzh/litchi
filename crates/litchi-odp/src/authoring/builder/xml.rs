//! Small XML codecs used by the semantic authoring layer.

use litchi_core::xml::escape_xml;

use litchi_odf_common::text::encode_text_content;
pub(crate) use litchi_odf_common::text::literal_space;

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
