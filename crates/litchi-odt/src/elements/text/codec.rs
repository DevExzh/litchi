//! Namespace-aware ODT text block decoding.
//!
//! The low-level event state machine remains private to the text-element
//! owner; this module provides the typed codec facade used by callers. Keeping
//! the facade separate lets future XML writers and snapshot edits share the
//! semantic [`Block`] model without coupling to parser state or wire details.

use super::model::Block;
use super::{
    Heading, ListLabel, Numbering, Paragraph, displayed_text_blocks, parse_block_at,
    parse_paragraph_at, parse_text_blocks,
};
use litchi_core::{
    Error, Result, SequentialTextWriter, TextOutputError, TextOutputOptions, TextOutputReport,
};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::borrow::Cow;
use std::io::Write;

const OFFICE_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:office:1.0";

/// Select the body text stream from a flat OpenDocument package.
///
/// Flat ODT files also carry master-page headers and footers in the same XML
/// document. The text-element API represents the body stream, so those
/// dedicated stories must not become body paragraphs. Packaged `content.xml`
/// and callers that provide an `office:text` fragment keep their existing
/// source unchanged.
fn body_text_source(xml: &str) -> Result<Cow<'_, str>> {
    let xml = crate::elements::xml::parsing_view(xml);
    let mut reader = NsReader::from_str(xml);
    let mut depth = 0usize;
    let mut body_depth = None;
    let mut root_is_text = false;
    let mut content_root = false;
    let mut closing = "";
    let mut root_namespace_attributes = Vec::new();
    let mut text_start = None;
    let mut text_end = None;

    loop {
        let event_start = reader.buffer_position();
        let event = reader
            .read_event()
            .map_err(|error| Error::InvalidFormat(format!("invalid ODF text XML: {error}")))?;
        match event {
            Event::Start(element) => {
                depth = depth.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("ODF text nesting depth overflow".into())
                })?;
                // Automatic styles cannot contain the document body. Skip
                // their contents here, retaining XML end-tag validation.
                if content_root
                    && depth == 2
                    && element.name().as_ref() == b"office:automatic-styles"
                    && office_name(
                        &reader.resolver().resolve_element(element.name()).0,
                        &element,
                        b"automatic-styles",
                    )
                {
                    reader.read_to_end(element.name()).map_err(|error| {
                        Error::InvalidFormat(format!("invalid ODF text XML: {error}"))
                    })?;
                    depth -= 1;
                    continue;
                }
                if depth != 1 && !matches!(element.local_name().as_ref(), b"body" | b"text") {
                    continue;
                }
                let namespace = reader.resolver().resolve_element(element.name()).0;
                if depth == 1 {
                    root_is_text = office_name(&namespace, &element, b"text");
                    closing = match element.name().as_ref() {
                        b"office:document-content"
                            if office_name(&namespace, &element, b"document-content") =>
                        {
                            "</office:body></office:document-content>"
                        },
                        b"office:document" if office_name(&namespace, &element, b"document") => {
                            "</office:body></office:document>"
                        },
                        _ => "",
                    };
                    content_root = !closing.is_empty();
                    root_namespace_attributes = namespace_attributes(&element)?;
                }
                if office_name(&namespace, &element, b"body") {
                    body_depth = Some(depth);
                    content_root &= depth == 2 && element.name().as_ref() == b"office:body";
                }
                if office_name(&namespace, &element, b"text")
                    && (root_is_text || body_depth == depth.checked_sub(1))
                {
                    // The usual package ends with these exact three closing
                    // tags. The block decoder validates the entire selected
                    // office:text element, so avoid tokenizing it twice.
                    if content_root
                        && depth == 3
                        && element.name().as_ref() == b"office:text"
                        && let Some(body) = xml.trim_end().strip_suffix(closing)
                        && body.ends_with("</office:text>")
                    {
                        text_start = Some(event_start);
                        text_end = Some(body.len() as u64);
                        break;
                    }
                    // The block decoder resolves namespaces inside the body.
                    // Only its outer range is needed here.
                    reader.read_to_end(element.name()).map_err(|error| {
                        Error::InvalidFormat(format!("invalid ODF text XML: {error}"))
                    })?;
                    depth -= 1;
                    if !root_is_text {
                        text_start = Some(event_start);
                        text_end = Some(reader.buffer_position());
                    }
                }
            },
            Event::End(_) => {
                if body_depth == Some(depth) {
                    body_depth = None;
                }
                depth = depth.checked_sub(1).ok_or_else(|| {
                    Error::InvalidFormat("ODF text element stack underflow".into())
                })?;
            },
            Event::Empty(_) => {},
            Event::Eof => break,
            _ => {},
        }
    }

    let (Some(start), Some(end)) = (text_start, text_end) else {
        return Ok(Cow::Borrowed(xml));
    };
    let start = usize::try_from(start)
        .map_err(|_| Error::InvalidFormat("flat ODT body text start overflows usize".into()))?;
    let end = usize::try_from(end)
        .map_err(|_| Error::InvalidFormat("flat ODT body text end overflows usize".into()))?;
    let fragment = xml
        .get(start..end)
        .ok_or_else(|| Error::InvalidFormat("flat ODT body text range is invalid UTF-8".into()))?;
    if root_namespace_attributes.is_empty() {
        return Ok(Cow::Borrowed(fragment));
    }
    let opening_end = fragment
        .find('>')
        .ok_or_else(|| Error::InvalidFormat("flat ODT body text root is incomplete".into()))?;
    let opening = &fragment[..opening_end];
    let mut declarations = String::new();
    for (name, value) in root_namespace_attributes {
        if !opening.contains(&name) {
            declarations.push(' ');
            declarations.push_str(&name);
            declarations.push_str("=\"");
            declarations.push_str(&value);
            declarations.push('"');
        }
    }
    if declarations.is_empty() {
        return Ok(Cow::Borrowed(fragment));
    }
    let mut selected = String::with_capacity(fragment.len() + declarations.len());
    selected.push_str(opening);
    selected.push_str(&declarations);
    selected.push_str(&fragment[opening_end..]);
    Ok(Cow::Owned(selected))
}

fn office_name(namespace: &ResolveResult<'_>, element: &BytesStart<'_>, local: &[u8]) -> bool {
    element.local_name().as_ref() == local
        && matches!(namespace, ResolveResult::Bound(Namespace(value)) if *value == OFFICE_NAMESPACE)
}

fn namespace_attributes(element: &BytesStart<'_>) -> Result<Vec<(String, String)>> {
    let mut output = Vec::new();
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!("invalid ODF text attribute: {error}"))
        })?;
        let key = attribute.key.as_ref();
        if key != b"xmlns" && !key.starts_with(b"xmlns:") {
            continue;
        }
        let name = String::from_utf8(key.to_vec())
            .map_err(|_| Error::InvalidFormat("non-UTF-8 ODF namespace attribute".into()))?;
        let value = String::from_utf8(attribute.value.to_vec())
            .map_err(|_| Error::InvalidFormat("non-UTF-8 ODF namespace value".into()))?;
        output.push((name, value));
    }
    Ok(output)
}

/// Collection of typed text-element codec operations.
pub struct Elements;

impl Elements {
    /// Decode all `text:p` and `text:h` blocks in document order.
    pub fn parse(xml_content: &str) -> Result<Vec<Block>> {
        let source = body_text_source(xml_content)?;
        parse_text_blocks(source.as_ref())
    }

    /// Decode all block-level text elements in document order.
    pub fn parse_blocks(xml_content: &str) -> Result<Vec<Block>> {
        Self::parse(xml_content)
    }

    /// Decode one visible paragraph or heading without retaining the other
    /// text blocks.
    ///
    /// The decoder still scans the complete input and applies the same XML,
    /// text, and resource-limit validation as [`Self::parse`].
    pub fn parse_block_at(xml_content: &str, index: usize) -> Result<Option<Block>> {
        let source = body_text_source(xml_content)?;
        parse_block_at(source.as_ref(), index)
    }

    /// Decode all paragraphs from an XML reader.
    pub fn parse_paragraphs(xml_content: &str) -> Result<Vec<Paragraph>> {
        Self::parse(xml_content).and_then(|blocks| {
            let mut paragraphs = Vec::new();
            paragraphs
                .try_reserve_exact(blocks.len())
                .map_err(|source| Error::Allocation {
                    resource: "ODT paragraph projection",
                    source,
                })?;
            for block in blocks {
                if let Some(paragraph) = block.into_paragraph() {
                    paragraphs.push(paragraph);
                }
            }
            Ok(paragraphs)
        })
    }

    /// Decode the paragraph at `index` without retaining the other text blocks.
    ///
    /// The decoder still scans the complete input and applies the same XML and
    /// resource-limit validation as [`Self::parse_paragraphs`].
    pub fn parse_paragraph_at(xml_content: &str, index: usize) -> Result<Option<Paragraph>> {
        let source = body_text_source(xml_content)?;
        parse_paragraph_at(source.as_ref(), index)
    }

    /// Decode all headings from XML content.
    pub fn parse_headings(xml_content: &str) -> Result<Vec<Heading>> {
        Self::parse(xml_content).and_then(|blocks| {
            let mut headings = Vec::new();
            headings
                .try_reserve_exact(blocks.len())
                .map_err(|source| Error::Allocation {
                    resource: "ODT heading projection",
                    source,
                })?;
            for block in blocks {
                if let Some(heading) = block.into_heading() {
                    headings.push(heading);
                }
            }
            Ok(headings)
        })
    }

    /// Extract visible text from all decoded blocks, preserving block breaks.
    ///
    /// Namespace-aware parsing includes blocks nested in lists, sections, and
    /// text boxes. Tracked-change definitions, note citations, and ruby
    /// pronunciation runs remain excluded by the decoder. The paragraphs of a
    /// footnote or endnote body are blocks of their own that follow the
    /// paragraph carrying the note: `Smith`, footnote 1 with the body `A note.`,
    /// then ` said.` reads as the line `Smith said.` followed by `A note.`.
    ///
    /// The decoder validates every block's attributes exactly like the
    /// retained-element parsers but builds no `Element` tree; only the
    /// per-block text is retained (see `displayed_text_blocks`).
    pub fn extract_text(xml_content: &str) -> Result<String> {
        Self::extract_with_styles(xml_content, None)
    }

    pub(crate) fn labels(xml_content: &str, styles: Option<&str>) -> Result<Vec<ListLabel>> {
        let display = super::display_source(xml_content, styles);
        let xml_content = display.as_ref();
        let source = body_text_source(xml_content)?;
        let mut labels = Vec::new();
        displayed_text_blocks(
            &source,
            Numbering::new(xml_content, styles),
            Some(&mut labels),
        )?;
        Ok(labels)
    }

    pub(crate) fn extract_with_styles(xml_content: &str, styles: Option<&str>) -> Result<String> {
        let display = super::display_source(xml_content, styles);
        let xml_content = display.as_ref();
        let source = body_text_source(xml_content)?;
        let mut texts =
            displayed_text_blocks(&source, Numbering::new(xml_content, styles), None)?.into_iter();
        let Some(mut output) = texts.next() else {
            return Ok(String::new());
        };
        // Block and text limits bound the sum, including one separator
        // before each remaining block.
        let extra = texts.as_slice().iter().map(|t| 1 + t.len()).sum();
        output
            .try_reserve_exact(extra)
            .map_err(|source| Error::Allocation {
                resource: "ODT full-text projection",
                source,
            })?;
        for text in texts {
            output.push('\n');
            output.push_str(&text);
        }
        Ok(output)
    }

    /// Write visible text blocks directly to a bounded sequential sink.
    pub(crate) fn write_text_to<W: Write + ?Sized>(
        xml_content: &str,
        styles: Option<&str>,
        output: &mut W,
        options: TextOutputOptions<'_>,
    ) -> std::result::Result<TextOutputReport, TextOutputError<Error>> {
        let mut writer = SequentialTextWriter::new(output, options);
        Self::write_text_to_with_writer(xml_content, styles, &mut writer)?;
        Ok(writer.finish())
    }

    /// Feed visible text blocks into an already-progressing sink writer.
    pub(crate) fn write_text_to_with_writer<'options, 'output, W: Write + ?Sized>(
        xml_content: &str,
        styles: Option<&str>,
        writer: &mut SequentialTextWriter<'options, 'output, W>,
    ) -> std::result::Result<(), TextOutputError<Error>> {
        let display = super::display_source(xml_content, styles);
        let xml_content = display.as_ref();
        let source = match body_text_source(xml_content) {
            Ok(source) => source,
            Err(error) => return Err(writer.document_error(error)),
        };
        super::write_text_blocks_to_writer(
            source.as_ref(),
            Numbering::new(xml_content, styles),
            writer,
        )
    }
}
