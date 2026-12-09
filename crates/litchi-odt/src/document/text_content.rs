//! The ordered content shared by text exports that omit review comments.

use std::borrow::Cow;

use litchi_core::{Error, Result};
use quick_xml::{NsReader, events::Event};

use super::codec::parse_hyperlinks;
use super::{Document, SourceBackedDocument};
use crate::elements::parser::{OrderElement, Parser};
use crate::elements::xml::{OFFICE_NAMESPACE, is_bound};
use crate::note::Note;

/// The text content outside `office:annotation` elements. Text selected by a
/// ranged annotation belongs to the document and stays in this projection.
pub struct TextContent<'a> {
    content: Cow<'a, str>,
    styles: Option<Cow<'a, str>>,
    owner: Owner<'a>,
}

enum Owner<'a> {
    Eager(&'a Document),
    Source(&'a SourceBackedDocument),
}

impl Document {
    /// Read the document's text content with review annotations omitted.
    pub fn text_content(&self) -> Result<TextContent<'_>> {
        TextContent::new(
            self.transaction_content_xml(),
            self.transaction_styles_xml(),
            Owner::Eager(self),
        )
    }
}

impl SourceBackedDocument {
    /// Read the retained text content with review annotations omitted.
    pub fn text_content(&self) -> Result<TextContent<'_>> {
        let text = TextContent::new(self.content_xml()?, self.styles_xml()?, Owner::Source(self));
        self.source_version()?;
        text
    }
}

impl<'a> TextContent<'a> {
    fn new(content: &'a str, styles: Option<&'a str>, owner: Owner<'a>) -> Result<Self> {
        Ok(Self {
            content: without_annotations(content)?,
            styles: styles.map(without_annotations).transpose()?,
            owner,
        })
    }

    /// Paragraphs, headings, lists and tables in document order.
    pub fn elements(&self) -> Result<Vec<OrderElement>> {
        Parser::parse_elements_in_order(&self.content)
    }

    /// The inline hyperlinks outside review comments.
    pub fn hyperlinks(&self) -> Result<Vec<(String, String)>> {
        parse_hyperlinks(&self.content)
    }

    /// The footnotes and endnotes outside review comments.
    pub fn notes(&self) -> Result<Vec<Note>> {
        crate::note::parse_notes(&self.content)
    }

    /// Whether the content or its styles contain an image.
    pub fn has_images(&self) -> Result<bool> {
        let images = match self.owner {
            Owner::Eager(document) => {
                document.images_in_parts(&self.content, self.styles.as_deref())
            },
            Owner::Source(document) => {
                document.images_in_parts(&self.content, self.styles.as_deref())
            },
        }?;
        Ok(!images.is_empty())
    }
}

fn without_annotations(content: &str) -> Result<Cow<'_, str>> {
    if !content.contains("annotation") {
        return Ok(Cow::Borrowed(content));
    }
    let mut reader = NsReader::from_str(content);
    let mut output = String::new();
    let mut copied = 0;
    let xml_error = |error| Error::InvalidFormat(format!("invalid ODT annotation XML: {error}"));
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = reader.read_resolved_event().map_err(xml_error)?;
        match event {
            Event::Eof => break,
            Event::Start(ref tag) | Event::Empty(ref tag)
                if is_bound(&ns, OFFICE_NAMESPACE)
                    && matches!(tag.local_name().as_ref(), b"annotation" | b"annotation-end") =>
            {
                if matches!(event, Event::Start(_)) {
                    reader.read_to_end(tag.name()).map_err(xml_error)?;
                }
                if copied == 0 {
                    output.try_reserve_exact(content.len()).map_err(|source| {
                        Error::Allocation {
                            resource: "ODT text outside annotations",
                            source,
                        }
                    })?;
                }
                output.push_str(&content[copied..start]);
                copied = reader.buffer_position() as usize;
            },
            _ => {},
        }
    }
    if copied == 0 {
        Ok(Cow::Borrowed(content))
    } else {
        output.push_str(&content[copied..]);
        Ok(Cow::Owned(output))
    }
}
