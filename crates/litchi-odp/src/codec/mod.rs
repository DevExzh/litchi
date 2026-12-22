mod parser;

pub mod content_source;

pub(crate) use parser::Parser;

/// Read one string per slide in the same order as [`crate::Slide::all_text`].
/// LF separates paragraphs and shapes. A vertical tab identifies a stored
/// `text:line-break` inside a paragraph.
///
/// # Errors
///
/// Returns the presentation reader's XML and resource errors.
pub fn slide_texts_with_line_breaks(
    content_xml: &str,
    styles_xml: Option<&str>,
) -> litchi_core::Result<Vec<String>> {
    Parser::slide_texts_with_line_breaks(content_xml, styles_xml)
}

/// Text collected during a slide scan, before the parsed shapes are released.
#[derive(Default)]
pub(crate) struct SlideTexts {
    pub(crate) values: Vec<String>,
    pub(crate) has_pictures: bool,
}
