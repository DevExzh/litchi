//! Typed, bounded ODF named drawing style resources.

#[doc(hidden)]
pub mod area;
pub mod fill_image;
pub mod gradient;
pub mod hatch;
pub mod marker;
pub mod opacity;
pub mod outline;
pub mod stroke_dash;

pub(crate) fn write_attribute(output: &mut String, name: &str, value: &str) {
    output.push(' ');
    output.push_str(name);
    output.push_str("=\"");
    escape_xml(output, value);
    output.push('\"');
}

pub(crate) fn escape_xml(output: &mut String, value: &str) {
    for character in value.chars() {
        match character {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            '"' => output.push_str("&quot;"),
            '\'' => output.push_str("&apos;"),
            _ => output.push(character),
        }
    }
}
